"""Strict pre-flight and Step 1 input/Excel validator (read-only, never modifies Excel)."""
import io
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
    r"(?:\s*[-–—]\s*.+$|\s*\([^)]*\)\s*$|\s+\b(?:xã(?!\s+hội\b)|phường|thị\s+trấn)\b\s+.+$)",
    re.IGNORECASE,
)

_UNICODE_EXPLICIT_LOCALITY_REGEX = re.compile(
    r"\b(?:xã(?!\s+hội\b|\s+viên\b|\s+duyệt\b|\s+phường\b)|phường|thị\s+trấn)\s+([^()\-–—,/•·∙⋅|;:\n]+)",
    re.IGNORECASE,
)
_ASCII_EXPLICIT_LOCALITY_REGEX = re.compile(
    r"\b(?:xa(?!\s+hoi\b|\s+vien\b|\s+duyet\b|\s+phuong\b)|phuong|thi\s+tran)\s+([a-z][a-z0-9\s]*)",
    re.IGNORECASE,
)
_LOCALITY_ADMIN_TAIL_REGEX = re.compile(
    r"\s+\b(?:tp|thanh\s+pho|tinh|huyen|quan|thi\s+xa|ha\s+noi|goi|"
    r"ky\s+cap\s+nhat|da\s+phe\s+duyet|cho\s+phe\s+duyet|yeu\s+cau\s+bo\s+sung|"
    r"da\s+tra|bi\s+tra|chua\s+tao|xem\s+ho\s+so|tra\s+lai|phe\s+duyet|"
    r"ho\s+so|nhiem\s+vu|da\s+gui|can\s+bo|nguoi\s+phe\s+duyet|trang\s+lam\s+viec)\b.*$",
    re.IGNORECASE,
)
_GENERIC_LOCALITY_PLACEHOLDERS = frozenset({
    "", "xa", "phuong", "thi tran", "cap xa", "cac xa", "cac phuong",
    "cac xa phuong", "tp ha noi", "ha noi", "duyet", "duyet dang uy",
})


COMMUNE_CODE_PREFIX_REGEX = re.compile(r"T\d{2}X\d+", re.IGNORECASE)


def extract_commune_code_prefix(unit_code: str) -> str:
    """Extract commune/ward administrative prefix (e.g. 'T01X00598' from 'QH-T01X00598.00' or 'CP-T01X00598.00.U003')."""
    m = COMMUNE_CODE_PREFIX_REGEX.search(unit_code or "")
    return m.group(0).upper() if m else ""


def contains_exact_unit_code(text: str, unit_code: str) -> bool:
    """Return True iff `text` contains `unit_code` as a complete standalone code token.

    Prevents parent unit codes like 'QH-T01X00562.00' (HĐND xã) from falsely matching
    child sub-unit codes like 'QH-T01X00562.00.U001' (Ban Kinh tế - Ngân sách) or '.M002'.
    """
    code = (unit_code or "").strip()
    if not code or not text:
        return False
    pattern = re.compile(
        r"(?<![A-ZĐ0-9.])" + re.escape(code) + r"(?![A-ZĐ0-9]|\.[A-ZĐ0-9])",
        re.IGNORECASE,
    )
    return pattern.search(text) is not None


def extract_explicit_localities(value: str) -> List[str]:
    """Extract all normalized ASCII commune/ward proper names (e.g. ['gia lam'], ['thuan an'])
    explicitly stated after 'xã'/'phường'/'thị trấn'.

    Replaces unit codes and V-versions with commas first so trailing Web/Desktop status labels
    ('QH-T01X00562.00 V146 Đã phê duyệt') never bleed into the locality name.
    Uses strict Unicode keywords whenever diacritics are present so words like 'Đan Phượng'
    are never mistaken for 'phường', and ignores phrases like 'Xã hội' / 'xã duyệt'.
    """
    raw = normalize_vn_tone_and_abbrevs(value)
    if not raw:
        return []
    cleaned = UNIT_CODE_REGEX.sub(" , ", raw)
    cleaned = re.sub(r"\b(?:goi|gn)-[a-z0-9-]+\b", " , ", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\bv\d+\b", " , ", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    has_diacritics = cleaned != strip_vietnamese_accents(cleaned)
    pattern = _UNICODE_EXPLICIT_LOCALITY_REGEX if has_diacritics else _ASCII_EXPLICIT_LOCALITY_REGEX
    results: List[str] = []
    for m in pattern.finditer(cleaned):
        loc = strip_vietnamese_accents(m.group(1))
        loc = re.sub(r"[^a-z0-9]+", " ", loc).strip()
        loc = _LOCALITY_ADMIN_TAIL_REGEX.sub("", loc).strip()
        if loc and loc not in _GENERIC_LOCALITY_PLACEHOLDERS and loc not in results:
            results.append(loc)
    return results


def extract_explicit_locality(value: str) -> str:
    """Return the last explicit locality name found in `value`, or '' if none."""
    locs = extract_explicit_localities(value)
    return locs[-1] if locs else ""

# Internal departments/boards or generic city-wide template names that legitimately appear
# in '1. A1_NhiemVu' column C inside a single commune/ward unit's workbook (especially HĐND/UBND/Đảng ủy).
# Strictly matches ONLY generic labels (without a specific commune/ward name), so two different
# communes/units accidentally mixed in one Excel will ALWAYS still be caught and blocked!
_INTERNAL_SUBUNIT_OR_GENERIC_REGEX = re.compile(
    r"^(?:"
    r"(?:thường\s+trực\s+)?(?:hội\s+đồng\s+nhân\s+dân|ủy\s+ban\s+nhân\s+dân|đảng\s+ủy|mặt\s+trận\s+tổ\s+quốc(?:\s+việt\s+nam)?)"
    r"(?:\s+cấp)?\s*(?:xã|phường|thị\s+trấn)(?:\s*\([^)]*\))?"
    r"|(?:ban\s+(?:kinh\s+tế\s*-\s*ngân\s+sách|văn\s+hóa\s*-\s*xã\s+hội|pháp\s+chế|đô\s+thị|xây\s+dựng\s+đảng|tổ\s+chức|tuyên\s+giáo|dân\s+vận|thường\s+trực|giám\s+đốc|giám\s+hiệu)"
    r"|ủy\s+ban\s+kiểm\s+tra"
    r"|thường\s+trực\s+hội\s+đồng\s+nhân\s+dân"
    r"|văn\s+phòng\s+(?:hội\s+đồng\s+nhân\s+dân|ủy\s+ban\s+nhân\s+dân|đảng\s+ủy)(?:\s*-\s*(?:ủy\s+ban\s+nhân\s+dân|hội\s+đồng\s+nhân\s+dân))?)"
    r"(?:\s+(?:hội\s+đồng\s+nhân\s+dân|ủy\s+ban\s+nhân\s+dân|đảng\s+ủy))?"
    r"(?:\s+cấp)?(?:\s+(?:xã|phường|thị\s+trấn))?(?:\s*\([^)]*\))?"
    r")$",
    re.IGNORECASE,
)


_MTTQ_MEMBER_ORG_REGEX = re.compile(
    r"^(?:"
    r"(?:cơ\s+quan\s+)?(?:ủy\s+ban\s+|uỷ\s+ban\s+|ub)?(?:mặt\s+trận\s+tổ\s+quốc|mttq)"
    r"|đoàn\s+tncs(?:\s+hồ\s+chí\s+minh)?"
    r"|hội\s+(?:lhpn|liên\s+hiệp\s+phụ\s+nữ|nông\s+dân|cựu\s+chiến\s+binh|ccb|chữ\s+thập\s+đỏ|"
    r"liên\s+hiệp\s+thanh\s+niên|lhtn|đồng\s+đội|nct|người\s+cao\s+tuổi|xã|phường)\b"
    r"|công\s+đoàn\b"
    r")",
    re.IGNORECASE,
)


def is_mttq_member_org_label(value: str) -> bool:
    """Return True iff `value` is Mặt trận Tổ quốc itself or an official commune-level MTTQ
    constituent socio-political organization (Đoàn TNCS, Hội LHPN, Hội Nông dân, Hội CCB,
    Công đoàn, Hội Chữ thập đỏ, Hội LHTN, Hội đồng Đội, Hội NCT, Hội xã/phường).
    """
    norm = normalize_vn_tone_and_abbrevs(value)
    if not norm:
        return True
    return _MTTQ_MEMBER_ORG_REGEX.match(norm) is not None


def is_generic_or_internal_subunit_name(value: str) -> bool:
    """Return True iff `value` is a generic template name ('HĐND cấp xã (các xã, phường TP Hà Nội)')
    or an internal department/board without a specific locality ('Ban Kinh tế - Ngân sách', 'Văn phòng HĐND-UBND xã').
    """
    norm = normalize_vn_tone_and_abbrevs(value)
    # Also expand compact hyphenated forms like 'hđnd-ubnd' -> 'hội đồng nhân dân - ủy ban nhân dân'
    norm = re.sub(r"\s*-\s*", " - ", norm)
    norm = re.sub(r"\bh[đd]nd\b", "hội đồng nhân dân", norm)
    norm = re.sub(r"\bubnd\b", "ủy ban nhân dân", norm)
    norm = re.sub(r"\s+", " ", norm).strip()
    if not norm:
        return True
    if _INTERNAL_SUBUNIT_OR_GENERIC_REGEX.match(norm) is not None:
        return True
    # Generic MTTQ agency header without any specific commune/ward locality
    if re.match(
        r"^(?:cơ\s+quan\s+)?(?:ủy\s+ban\s+)?mặt\s+trận\s+tổ\s+quốc(?:\s+việt\s+nam)?(?:\s+cấp\s+(?:xã|phường|thị\s+trấn))?$",
        norm,
        re.IGNORECASE,
    ):
        return True
    return False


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

    # Safety guard: if BOTH strings explicitly state commune/ward name(s) and have ZERO overlap
    # (e.g., 'Hội đồng nhân dân xã Gia Lâm' vs 'Hội đồng nhân dân xã Bình Minh'), NEVER match!
    a_locs = extract_explicit_localities(name_a)
    b_locs = extract_explicit_localities(name_b)
    if a_locs and b_locs and not (set(a_locs) & set(b_locs)):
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


def parse_credentials_line(line: str, source_label: str = "Tài khoản") -> Credentials:
    """Public parser for a single 'TK | MK' credential line."""
    return _parse_credentials_line(line, source_label)


def parse_merged_info_file(
    file_path: Path,
    hierarchy_levels: int = 2,
) -> Tuple[Optional[Credentials], Credentials, Credentials, str]:
    """Parse single merged .txt file:
    - When hierarchy_levels == 2 (2 cấp: 1 Bí thư + 1 Nhập liệu): EXACTLY 3 non-empty lines:
        Line 1: TK_bi_thu | MK_bi_thu
        Line 2: TK_nhap_lieu | MK_nhap_lieu
        Line 3: ma_don_vi
    - When hierarchy_levels == 3 (3 cấp: 2 Bí thư + 1 Nhập liệu): EXACTLY 4 non-empty lines:
        Line 1: TK_bi_thu_cap_tren | MK_bi_thu_cap_tren
        Line 2: TK_bi_thu_cap_duoi | MK_bi_thu_cap_duoi
        Line 3: TK_nhap_lieu | MK_nhap_lieu
        Line 4: ma_don_vi
    Returns (upper_secretary_creds_or_None, secretary_creds, unit_creds, unit_code).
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

    levels = 3 if int(hierarchy_levels) == 3 else 2
    lines = [line.strip() for line in raw.splitlines() if line.strip()]
    if levels == 3:
        if len(lines) != 4:
            raise ValueError(
                f"Tệp {file_path.name} phải chứa ĐÚNG 4 dòng ở chế độ '3 cấp' "
                f"(Dòng 1: TK|MK Bí thư Cấp trên, Dòng 2: TK|MK Bí thư Cấp dưới, "
                f"Dòng 3: TK|MK đơn vị, Dòng 4: Mã đơn vị), hiện có {len(lines)} dòng."
            )
        upper_creds = _parse_credentials_line(lines[0], f"Dòng 1 (Bí thư Cấp trên) trong {file_path.name}")
        sec_creds = _parse_credentials_line(lines[1], f"Dòng 2 (Bí thư Cấp dưới) trong {file_path.name}")
        unit_creds = _parse_credentials_line(lines[2], f"Dòng 3 (Nhập liệu đơn vị) trong {file_path.name}")
        unit_code = _parse_unit_code_line(lines[3], f"Dòng 4 (Mã đơn vị) trong {file_path.name}")
        return upper_creds, sec_creds, unit_creds, unit_code

    if len(lines) != 3:
        raise ValueError(
            f"Tệp {file_path.name} phải chứa ĐÚNG 3 dòng ở chế độ '2 cấp' "
            f"(Dòng 1: TK|MK Bí thư, Dòng 2: TK|MK đơn vị, Dòng 3: Mã đơn vị), hiện có {len(lines)} dòng."
        )
    sec_creds = _parse_credentials_line(lines[0], f"Dòng 1 (Bí thư) trong {file_path.name}")
    unit_creds = _parse_credentials_line(lines[1], f"Dòng 2 (Nhập liệu đơn vị) trong {file_path.name}")
    unit_code = _parse_unit_code_line(lines[2], f"Dòng 3 (Mã đơn vị) trong {file_path.name}")
    return None, sec_creds, unit_creds, unit_code


def has_all_required_sheets(xlsx_path: Path) -> Tuple[bool, List[str], List[str]]:
    """Fast read-only check whether an .xlsx file contains all 10 REQUIRED_EXCEL_SHEETS.

    Returns `(has_all, present_required_sheets, missing_required_sheets)`.
    Never modifies the file.
    """
    wb = None
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        names = list(wb.sheetnames)
        present = [s for s in REQUIRED_EXCEL_SHEETS if s in names]
        missing = [s for s in REQUIRED_EXCEL_SHEETS if s not in names]
        return len(missing) == 0, present, missing
    except Exception:
        return False, [], list(REQUIRED_EXCEL_SHEETS)
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def has_all_required_sheets_bytes(raw_bytes: bytes) -> Tuple[bool, List[str], List[str]]:
    """Fast in-memory read-only check whether .xlsx bytes contain all 10 REQUIRED_EXCEL_SHEETS."""
    wb = None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        names = list(wb.sheetnames)
        present = [s for s in REQUIRED_EXCEL_SHEETS if s in names]
        missing = [s for s in REQUIRED_EXCEL_SHEETS if s not in names]
        return len(missing) == 0, present, missing
    except Exception:
        return False, [], list(REQUIRED_EXCEL_SHEETS)
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def _inspect_loaded_workbook(wb, file_path_str: str, file_name: str) -> ExcelMetadata:
    """Shared read-only inspection of an already-opened openpyxl workbook (sheets, A1!C3+, A1!E3+, D2)."""
    sheet_names = list(wb.sheetnames)
    fake_path = Path(file_name)

    missing = [s for s in REQUIRED_EXCEL_SHEETS if s not in sheet_names]
    if missing:
        raise ValueError(
            f"File Excel '{file_name}' thiếu {len(missing)} sheet bắt buộc: {', '.join(missing)}"
        )

    ws_a1 = wb["1. A1_NhiemVu"]
    unit_names_found: List[str] = []
    periods_found: List[str] = []
    a1_rows = 0

    for _row_idx, row in enumerate(ws_a1.iter_rows(min_row=3, max_col=7, values_only=True), start=3):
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
        raise ValueError(f"Sheet '1. A1_NhiemVu' trong '{file_name}' không có dòng dữ liệu nào (từ hàng 3).")

    fallback_name = extract_unit_name_from_filename(fake_path)
    if not unit_names_found:
        if not fallback_name:
            raise ValueError(
                f"Không tìm thấy tên đơn vị ở cột C (từ C3) trong sheet '1. A1_NhiemVu' "
                f"và không đọc được tên đơn vị từ tên file '{file_name}'."
            )
        primary_unit_name = fallback_name
    else:
        unique_raw = list(dict.fromkeys(unit_names_found))
        is_mttq_workbook = (
            "MT-" in fake_path.stem.upper()
            or "mat_tran" in strip_vietnamese_accents(fake_path.stem).lower()
            or any("mặt trận tổ quốc" in normalize_vn_tone_and_abbrevs(n) for n in unique_raw)
        )
        concrete_names = [n for n in unique_raw if not is_generic_or_internal_subunit_name(n)]

        if is_mttq_workbook and concrete_names:
            non_member = [n for n in concrete_names if not is_mttq_member_org_label(n)]
            if not non_member:
                explicit_locs = []
                for n in concrete_names:
                    for loc in extract_explicit_localities(n):
                        if loc not in explicit_locs:
                            explicit_locs.append(loc)
                if len(explicit_locs) > 1:
                    raise ValueError(
                        f"Sheet '1. A1_NhiemVu' cột C trộn lẫn nhiều xã/phường khác nhau: {', '.join(explicit_locs[:3])}"
                    )
                mttq_umbrella = [
                    n for n in concrete_names
                    if "mặt trận tổ quốc" in normalize_vn_tone_and_abbrevs(n)
                ]
                if mttq_umbrella and fallback_name:
                    fn_match = [n for n in mttq_umbrella if unit_names_match(n, fallback_name)]
                    primary_unit_name = (
                        max(fn_match, key=lambda s: len(s)) if fn_match else mttq_umbrella[0]
                    )
                elif mttq_umbrella:
                    primary_unit_name = max(mttq_umbrella, key=lambda s: len(s))
                else:
                    primary_unit_name = fallback_name or concrete_names[0]
            else:
                anchor = min(concrete_names, key=lambda s: len(_canonical_ascii_tokens(s)))
                mismatched = [n for n in concrete_names if not unit_names_match(anchor, n)]
                if mismatched:
                    raise ValueError(
                        f"Sheet '1. A1_NhiemVu' cột C có nhiều tên đơn vị khác nhau: {', '.join(concrete_names[:3])}"
                    )
                primary_unit_name = anchor
        elif not concrete_names:
            primary_unit_name = fallback_name or unique_raw[0]
        else:
            anchor = min(concrete_names, key=lambda s: len(_canonical_ascii_tokens(s)))
            mismatched = [n for n in concrete_names if not unit_names_match(anchor, n)]
            if mismatched:
                raise ValueError(
                    f"Sheet '1. A1_NhiemVu' cột C có nhiều tên đơn vị khác nhau: {', '.join(concrete_names[:3])}"
                )
            if fallback_name:
                fn_matching = [n for n in concrete_names if unit_names_match(n, fallback_name)]
                primary_unit_name = (
                    min(fn_matching, key=lambda s: len(_canonical_ascii_tokens(s)))
                    if fn_matching
                    else anchor
                )
            else:
                primary_unit_name = anchor

    primary_period = periods_found[0] if periods_found else ""
    if not primary_period:
        raise ValueError(
            f"Không tìm thấy Kỳ kê khai ở cột E (từ E3) trong sheet '1. A1_NhiemVu' của '{file_name}'."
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
        raise ValueError(f"Sheet '10. D2_PhuongAn' trong '{file_name}' không có dòng dữ liệu nào (từ hàng 3).")

    return ExcelMetadata(
        file_path=file_path_str,
        file_name=file_name,
        sheet_names=sheet_names,
        unit_name=primary_unit_name,
        period_text=primary_period,
        a1_row_count=a1_rows,
        d2_row_count=d2_rows,
    )


def inspect_excel_bytes(raw_bytes: bytes, file_name: str, file_path_str: str = "") -> ExcelMetadata:
    """Read-only inspection of workbook bytes directly in memory (safe for ZIP entries & >260-char paths)."""
    wb = None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        return _inspect_loaded_workbook(wb, file_path_str or file_name, file_name)
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Không mở/đọc được file Excel '{file_name}': {exc}") from exc
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def inspect_excel_file(xlsx_path: Path) -> ExcelMetadata:
    """Read-only inspection of workbook sheets, unit name (A1!C3+), and period (A1!E3+)."""
    wb = None
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        return _inspect_loaded_workbook(wb, str(xlsx_path), xlsx_path.name)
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
    hierarchy_levels: int = 2,
) -> UnitInput:
    """Validate a single unit subfolder strictly according to 2-tier (3-line) or 3-tier (4-line) rules."""
    if not folder_path.exists() or not folder_path.is_dir():
        raise ValueError(f"Thư mục không tồn tại: {folder_path}")

    levels = 3 if int(hierarchy_levels) == 3 else 2

    # 1. Exactly ONE merged .txt file (3 lines for 2 cấp, 4 lines for 3 cấp)
    all_entries = list(folder_path.iterdir())
    txt_files = [
        p for p in all_entries
        if p.is_file() and p.suffix.lower() == ".txt" and not p.name.startswith("~$")
    ]
    req_desc = (
        "4 dòng: Dòng 1 TK|MK Bí thư Cấp trên, Dòng 2 TK|MK Bí thư Cấp dưới, Dòng 3 TK|MK đơn vị, Dòng 4 Mã đơn vị"
        if levels == 3
        else "3 dòng: Dòng 1 TK|MK Bí thư, Dòng 2 TK|MK đơn vị, Dòng 3 Mã đơn vị"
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

    upper_creds, sec_creds, unit_creds, unit_code = parse_merged_info_file(
        txt_files[0],
        hierarchy_levels=levels,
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
        upper_secretary_creds=upper_creds,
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
    hierarchy_levels: int = 2,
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
                hierarchy_levels=hierarchy_levels,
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
