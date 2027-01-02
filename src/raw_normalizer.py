"""Offline 100%-deterministic Raw Data Normalizer for VTVL Auto Tool (v2.4.0).

Accepts arbitrary raw inputs (one or more .zip files — including nested .zip inside .zip,
Windows >260-char paths, and/or messy folders containing .docx/.pdf/auxiliary .xlsx) and:
  1. Filters strictly by 10-sheet VTVL workbook structure (REQUIRED_EXCEL_SHEETS), read-only!
     Auxiliary files (.docx, .pdf, non-10-sheet .xlsx like 2_Danh-sach-...) are separated
     cleanly into `ignored_files` (never silently mixed or dropped without trace).
  2. Runs full Step 1 validation upfront (`inspect_excel_bytes`) on every 10-sheet candidate.
  3. Extracts `doc_code`, canonical Vietnamese `ward` (using 126 Hanoi Resolution 1656/2025
     communes/wards dictionary + A1!C3 Unicode + sibling hint + folder/filename), and `unit_name`.
  4. Computes SHA-256 on raw bytes:
       - Identical bytes sharing `doc_code` -> auto-deduplicated to 1 copy with audit note.
       - DIFFERENT bytes sharing `doc_code` -> flagged RED (`DUPLICATE_CONFLICT`, selected=False)
         requiring explicit user selection of exactly 1 copy before export!
  5. Exports byte-for-byte untouched original .xlsx files into `<out_dir>/EXCEL_KE_KHAI/`
     (with SHA-256 post-write verification!) + pastel `<out_dir>/DS_TaiKhoan_Chuan.xlsx`.
"""
from __future__ import annotations

import hashlib
import io
import logging
import os
import re
import shutil
import subprocess
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .account_excel_store import _set_cell_safe, create_account_template_xlsx
from .constants import REQUIRED_EXCEL_SHEETS
from .excel_matcher import IGNORED_FILENAMES_CF
from .validator import (
    UNIT_CODE_REGEX,
    extract_explicit_localities,
    extract_unit_name_from_filename,
    has_all_required_sheets_bytes,
    inspect_excel_bytes,
    is_generic_or_internal_subunit_name,
    normalize_vn_tone_and_abbrevs,
    periods_match,
    strip_vietnamese_accents,
)

# ---------------------------------------------------------------------------
# Canonical 126 Hanoi Communes & Wards (Resolution 1656/NQ-UBTVQH15, 2025)
# 51 Phường + 75 Xã — 100% offline diacritic restoration without AI!
# ---------------------------------------------------------------------------
HANOI_51_WARDS: Tuple[str, ...] = (
    "Ba Đình", "Ngọc Hà", "Giảng Võ", "Hoàn Kiếm", "Cửa Nam",
    "Hai Bà Trưng", "Vĩnh Tuy", "Bạch Mai", "Đống Đa", "Kim Liên",
    "Văn Miếu - Quốc Tử Giám", "Láng", "Ô Chợ Dừa", "Hồng Hà", "Lĩnh Nam",
    "Hoàng Mai", "Vĩnh Hưng", "Tương Mai", "Định Công", "Hoàng Liệt",
    "Yên Sở", "Thanh Xuân", "Khương Đình", "Phương Liệt", "Cầu Giấy",
    "Nghĩa Đô", "Yên Hòa", "Tây Hồ", "Phú Thượng", "Tây Tựu",
    "Phú Diễn", "Xuân Đỉnh", "Đông Ngạc", "Thượng Cát", "Từ Liêm",
    "Xuân Phương", "Tây Mỗ", "Đại Mỗ", "Long Biên", "Bồ Đề",
    "Việt Hưng", "Phúc Lợi", "Hà Đông", "Dương Nội", "Yên Nghĩa",
    "Phú Lương", "Kiến Hưng", "Thanh Liệt", "Chương Mỹ", "Sơn Tây",
    "Tùng Thiện",
)

HANOI_75_COMMUNES: Tuple[str, ...] = (
    "Thanh Trì", "Đại Thanh", "Nam Phù", "Ngọc Hồi", "Thượng Phúc",
    "Thường Tín", "Chương Dương", "Hồng Vân", "Phú Xuyên", "Phượng Dực",
    "Chuyên Mỹ", "Đại Xuyên", "Thanh Oai", "Bình Minh", "Tam Hưng",
    "Dân Hòa", "Vân Đình", "Ứng Thiên", "Hòa Xá", "Ứng Hòa",
    "Mỹ Đức", "Hồng Sơn", "Phúc Sơn", "Hương Sơn", "Phú Nghĩa",
    "Xuân Mai", "Trần Phú", "Hòa Phú", "Quảng Bị", "Minh Châu",
    "Quảng Oai", "Vật Lại", "Cổ Đô", "Bất Bạt", "Suối Hai",
    "Ba Vì", "Yên Bài", "Đoài Phương", "Phúc Thọ", "Phúc Lộc",
    "Hát Môn", "Thạch Thất", "Hạ Bằng", "Tây Phương", "Hòa Lạc",
    "Yên Xuân", "Quốc Oai", "Hưng Đạo", "Kiều Phú", "Phú Cát",
    "Hoài Đức", "Dương Hòa", "Sơn Đồng", "An Khánh", "Đan Phượng",
    "Ô Diên", "Liên Minh", "Gia Lâm", "Thuận An", "Bát Tràng",
    "Phù Đổng", "Thư Lâm", "Đông Anh", "Phúc Thịnh", "Thiên Lộc",
    "Vĩnh Thanh", "Mê Linh", "Yên Lãng", "Tiến Thắng", "Quang Minh",
    "Sóc Sơn", "Đa Phúc", "Nội Bài", "Trung Giã", "Kim Anh",
)


def _ascii_slug(text: str) -> str:
    s = strip_vietnamese_accents(unicodedata.normalize("NFC", text or "")).lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


# Lookup tables built once at import time
_HANOI_EXPLICIT_MAP: Dict[str, str] = {}  # "phuong ba dinh" -> "Phường Ba Đình", "xa ung thien" -> "Xã Ứng Thiên"
_HANOI_BARE_MAP: Dict[str, str] = {}      # "ba dinh" -> "Phường Ba Đình", "ung thien" -> "Xã Ứng Thiên"

for _w in HANOI_51_WARDS:
    _slug = _ascii_slug(_w)
    _canon = f"Phường {_w}"
    _HANOI_EXPLICIT_MAP[f"phuong {_slug}"] = _canon
    _HANOI_BARE_MAP[_slug] = _canon

for _c in HANOI_75_COMMUNES:
    _slug = _ascii_slug(_c)
    _canon = f"Xã {_c}"
    _HANOI_EXPLICIT_MAP[f"xa {_slug}"] = _canon
    _HANOI_BARE_MAP.setdefault(_slug, _canon)

# Sorted longest-first so "phuong van mieu quoc tu giam" matches before shorter tokens
_HANOI_EXPLICIT_SORTED: Tuple[Tuple[str, str], ...] = tuple(
    sorted(_HANOI_EXPLICIT_MAP.items(), key=lambda kv: len(kv[0]), reverse=True)
)

_UNICODE_WARD_RE = re.compile(
    r"\b((?:xã(?!\s+hội\b|\s+viên\b|\s+duyệt\b|\s+phường\b)|phường|thị\s+trấn)\s+[^—\-–|,;(\n/\\]+)",
    re.IGNORECASE,
)
_ASCII_WARD_RE = re.compile(
    r"\b((?:xa(?!\s+hoi\b|\s+vien\b|\s+duyet\b|\s+phuong\b)|phuong|thi\s+tran)\s+[a-zA-Z0-9\s]+)",
    re.IGNORECASE,
)
_TRAILING_WARD_NOISE_RE = re.compile(
    r"\s+(?:tp|thanh\s+pho|ha\s+noi|tinh|huyen|quan|thi\s+xa|v\d+|noi\s+bo|du\s+thao|goi\s*\d+|mttq|ubnd|hdnd|dang\s+uy)\b.*$",
    re.IGNORECASE,
)


class RawNormStatus(str, Enum):
    VALID = "VALID"
    WARNING = "WARNING"
    DUPLICATE_CONFLICT = "DUPLICATE_CONFLICT"
    ERROR = "ERROR"


@dataclass
class RawFileRecord:
    record_id: str
    source_label: str
    file_name: str
    doc_code: str = ""
    ward: str = ""
    unit_name: str = ""
    period_text: str = ""
    a1_rows: int = 0
    d2_rows: int = 0
    sha256: str = ""
    size_bytes: int = 0
    status: RawNormStatus = RawNormStatus.VALID
    selected: bool = True
    conflict_group: str = ""
    identical_duplicate_count: int = 0
    identical_duplicate_sources: List[str] = field(default_factory=list)
    note: str = ""
    raw_bytes: Optional[bytes] = None
    source_disk_path: Optional[str] = None
    parent_hint_key: str = ""

    def read_bytes(self) -> bytes:
        if self.raw_bytes is not None:
            return self.raw_bytes
        if self.source_disk_path:
            return _read_file_long_path(Path(self.source_disk_path))
        raise FileNotFoundError(f"Không còn dữ liệu gốc cho file '{self.file_name}'.")

    @property
    def short_sha(self) -> str:
        return self.sha256[:8] if self.sha256 else ""


@dataclass
class IgnoredFileRecord:
    source_label: str
    file_name: str
    reason: str
    size_bytes: int = 0


@dataclass
class RawScanResult:
    records: List[RawFileRecord] = field(default_factory=list)
    ignored_files: List[IgnoredFileRecord] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    @property
    def valid_count(self) -> int:
        return sum(1 for r in self.records if r.status == RawNormStatus.VALID)

    @property
    def warning_count(self) -> int:
        return sum(1 for r in self.records if r.status == RawNormStatus.WARNING)

    @property
    def conflict_count(self) -> int:
        return sum(1 for r in self.records if r.status == RawNormStatus.DUPLICATE_CONFLICT)

    @property
    def error_count(self) -> int:
        return sum(1 for r in self.records if r.status == RawNormStatus.ERROR)

    @property
    def summary_text(self) -> str:
        return (
            f"Tổng 10-sheet: {len(self.records)} | Hợp lệ: {self.valid_count} | "
            f"Cảnh báo: {self.warning_count} | Trùng khác nội dung: {self.conflict_count} | "
            f"Lỗi: {self.error_count} | File phụ đã loại: {len(self.ignored_files)}"
        )


@dataclass
class RawExportResult:
    output_dir: Path
    excel_dir: Path
    account_excel_path: Path
    exported_count: int
    skipped_count: int
    sha256_verified: bool
    warnings: List[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Internal helpers (long paths, Vietnamese ward/unit canonicalization, hints)
# ---------------------------------------------------------------------------
def _to_long_path_str(p: Path) -> str:
    """Always use Windows extended-length path prefix (`\\\\?\\`) so os.walk & open()
    NEVER silently skip deep nested directories exceeding 260 chars (MAX_PATH)!
    """
    raw = str(p)
    if os.name == "nt" and raw.startswith("\\\\?\\"):
        return raw
    s = os.path.abspath(raw)
    if os.name == "nt" and not s.startswith("\\\\?\\"):
        if s.startswith("\\\\"):
            return "\\\\?\\UNC\\" + s[2:]
        return "\\\\?\\" + s
    return s


def _read_file_long_path(p: Path) -> bytes:
    with open(_to_long_path_str(p), "rb") as fh:
        return fh.read()


def _decode_zip_member_name(info: zipfile.ZipInfo) -> str:
    """Fix mojibake for non-UTF-8 ZIP archives created on Windows while preserving valid UTF-8."""
    name = info.filename
    if info.flag_bits & 0x800:
        return name
    try:
        raw = name.encode("cp437")
        return raw.decode("utf-8")
    except Exception:
        return name


def _canonicalize_ward_from_text(text: str) -> Tuple[str, bool]:
    """Extract canonical Vietnamese ward/commune label ('Xã ...' / 'Phường ...' / 'Thị trấn ...').

    Returns `(ward_label, is_vietnamese_confident)`.
    """
    if not text or not text.strip():
        return "", False

    norm = unicodedata.normalize("NFC", text).strip()
    norm = norm.replace("_", " ").replace("-", " ")
    norm = re.sub(r"\s+", " ", norm).strip()

    # 1. Exact match against Hanoi 126 canonical communes/wards (explicit prefix 'xa ...' / 'phuong ...')
    slug = f" {_ascii_slug(norm)} "
    for key_slug, canon in _HANOI_EXPLICIT_SORTED:
        if f" {key_slug} " in slug:
            return canon, True

    # 2. If text already has Vietnamese diacritics, extract explicit Unicode ward directly (works for ALL 34 provinces!)
    has_diacritics = norm != strip_vietnamese_accents(norm)
    if has_diacritics:
        m = _UNICODE_WARD_RE.search(norm)
        if m:
            raw_w = m.group(1).strip(" .,;:-–—()")
            raw_w = _TRAILING_WARD_NOISE_RE.sub("", raw_w).strip(" .,;:-–—()")
            # Check if extracted locality resolves cleanly in Hanoi dictionary too (fixes old tone like 'Hoà')
            ex_slug = _ascii_slug(raw_w)
            if ex_slug in _HANOI_EXPLICIT_MAP:
                return _HANOI_EXPLICIT_MAP[ex_slug], True
            if raw_w and len(raw_w.split()) >= 2:
                # Normalize capitalization of prefix: 'xã ...' -> 'Xã ...', 'phường ...' -> 'Phường ...'
                if raw_w.lower().startswith("xã "):
                    return "Xã " + raw_w[3:].strip(), True
                if raw_w.lower().startswith("phường "):
                    return "Phường " + raw_w[7:].strip(), True
                if raw_w.lower().startswith("thị trấn "):
                    return "Thị trấn " + raw_w[9:].strip(), True
                return raw_w[0].upper() + raw_w[1:], True

    # 3. Bare locality name check against Hanoi 126 when explicit 'xã'/'phường' was omitted
    for loc in extract_explicit_localities(norm):
        if loc in _HANOI_BARE_MAP:
            return _HANOI_BARE_MAP[loc], True

    # 4. Fallback ASCII extraction (non-Hanoi file without diacritics) -> confident=False so UI flags gentle warning
    m_ascii = _ASCII_WARD_RE.search(slug.strip())
    if m_ascii:
        raw_a = m_ascii.group(1).strip()
        raw_a = _TRAILING_WARD_NOISE_RE.sub("", raw_a).strip()
        parts = raw_a.split()
        if len(parts) >= 2:
            if parts[0] == "xa":
                return "Xã " + " ".join(w.capitalize() for w in parts[1:4]), False
            if parts[0] == "phuong":
                return "Phường " + " ".join(w.capitalize() for w in parts[1:4]), False
            if parts[0] == "thi" and len(parts) >= 3 and parts[1] == "tran":
                return "Thị trấn " + " ".join(w.capitalize() for w in parts[2:5]), False

    return "", False


def _read_sibling_aux_hint(raw_bytes: bytes) -> Tuple[str, str]:
    """Read-only extraction of clean Vietnamese unit_name & ward from sibling auxiliary Excel
    (such as boss's '2_Danh-sach-viec-doi-so-phut_*.xlsx' row 1-4 header).
    """
    wb = None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        if not wb.sheetnames:
            return "", ""
        ws = wb[wb.sheetnames[0]]
        keywords = (
            "mặt trận tổ quốc",
            "ủy ban nhân dân",
            "hội đồng nhân dân",
            "đảng ủy",
            "trường ",
            "trạm y tế",
            "trung tâm",
        )
        for row in ws.iter_rows(min_row=1, max_row=5, max_col=3, values_only=True):
            for cell in row or ():
                if cell is None:
                    continue
                val = " ".join(str(cell).split()).strip()
                low = normalize_vn_tone_and_abbrevs(val)
                if any(k in low for k in keywords):
                    cleaned = re.split(r"\s*[—–|(]", val)[0].strip()
                    ward, confident = _canonicalize_ward_from_text(cleaned)
                    if cleaned and (ward or confident):
                        return cleaned, ward
        return "", ""
    except Exception:
        return "", ""
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def _extract_doc_code_from_candidates(*candidates: str) -> str:
    for text in candidates:
        if not text:
            continue
        cleaned = re.sub(r"\.(?:xlsx|xls|xlsm|xlsb|zip|rar|7z|txt|pdf|docx?)$", "", text.strip(), flags=re.IGNORECASE)
        m = UNIT_CODE_REGEX.search(cleaned)
        if m:
            return m.group(0).strip().upper()
    return ""


def _build_canonical_unit_name(
    raw_unit_name: str,
    doc_code: str,
    ward: str,
    sibling_unit_name: str,
    file_name: str,
) -> str:
    """Select the cleanest official Vietnamese unit_name."""
    # Prefer sibling authoritative Vietnamese unit_name if raw_unit_name is ASCII-only, generic, or a sub-org
    raw_clean = " ".join((raw_unit_name or "").split()).strip()
    sib_clean = " ".join((sibling_unit_name or "").split()).strip()

    if sib_clean and (
        not raw_clean
        or is_generic_or_internal_subunit_name(raw_clean)
        or raw_clean == strip_vietnamese_accents(raw_clean)
        or ("MT-" in (doc_code or "").upper() and "mặt trận tổ quốc" not in normalize_vn_tone_and_abbrevs(raw_clean))
    ):
        return sib_clean

    if raw_clean and not is_generic_or_internal_subunit_name(raw_clean):
        # If raw_clean has Vietnamese diacritics, keep it!
        if raw_clean != strip_vietnamese_accents(raw_clean):
            return raw_clean

    # If it's clearly an MTTQ workbook and we know the canonical Vietnamese ward, construct clean name
    code_up = (doc_code or "").upper()
    fn_low = strip_vietnamese_accents(file_name or "").lower()
    if ward:
        w_lower = ward[0].lower() + ward[1:]
        if code_up.startswith("MT-") or "mttq" in fn_low or "mat_tran" in fn_low or "mat-tran" in fn_low:
            return f"Ủy ban Mặt trận Tổ quốc Việt Nam {w_lower}"
        if code_up.startswith("QH-") and ("hdnd" in fn_low or "hoi_dong" in fn_low):
            return f"Hội đồng nhân dân {w_lower}"
        if (code_up.startswith("Đ-") or code_up.startswith("D-")) and ("dang_uy" in fn_low or "dang-uy" in fn_low):
            return f"Đảng ủy {w_lower}"
        if code_up.startswith("CP-") and ("ubnd" in fn_low or "uy_ban" in fn_low) and ".U" not in code_up:
            return f"Ủy ban nhân dân {w_lower}"

    return raw_clean or sib_clean or extract_unit_name_from_filename(Path(file_name))


def _find_external_archive_tool() -> Tuple[Optional[str], Optional[str]]:
    """Locate 7z or UnRAR executable on Windows if installed (for .rar / .7z support)."""
    candidates_7z = [
        shutil.which("7z"),
        r"C:\Program Files\7-Zip\7z.exe",
        r"C:\Program Files (x86)\7-Zip\7z.exe",
    ]
    for c in candidates_7z:
        if c and Path(c).exists():
            return "7z", str(c)
    candidates_unrar = [
        shutil.which("unrar"),
        r"C:\Program Files\WinRAR\UnRAR.exe",
        r"C:\Program Files (x86)\WinRAR\UnRAR.exe",
    ]
    for c in candidates_unrar:
        if c and Path(c).exists():
            return "unrar", str(c)
    return None, None


def _classify_non_xlsx_reason(file_name: str) -> str:
    ext = Path(file_name).suffix.lower()
    if ext in (".docx", ".doc"):
        return f"File văn bản/hướng dẫn ({ext})"
    if ext == ".pdf":
        return "File PDF tài liệu"
    if ext in (".txt", ".md", ".csv"):
        return f"File văn bản ({ext})"
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"):
        return f"File hình ảnh ({ext})"
    if ext in (".xls", ".xlsm", ".xlsb"):
        return f"File Excel định dạng cũ/macro ({ext} — hệ thống yêu cầu .xlsx)"
    return f"File khác ({ext or 'không đuôi'})"


# ---------------------------------------------------------------------------
# Main Scanner
# ---------------------------------------------------------------------------
def scan_raw_sources(
    sources: Sequence[str | Path],
    expected_period: str = "",
    logger: Optional[logging.Logger] = None,
) -> RawScanResult:
    """Recursively scan arbitrary .zip files (including nested .zip), folders, and .xlsx files.

    Read-only: NEVER modifies any user input file.
    """
    log = logger or logging.getLogger("vtvl_auto")
    result = RawScanResult()
    if not sources:
        return result

    raw_candidates: List[RawFileRecord] = []
    sibling_hints: Dict[str, Tuple[str, str]] = {}  # parent_hint_key -> (unit_name, ward)
    temp_extract_dirs: List[Path] = []
    rec_counter = 0

    def _next_id() -> str:
        nonlocal rec_counter
        rec_counter += 1
        return f"RAW-{rec_counter:04d}"

    def _process_xlsx_entry(
        source_label: str,
        file_name: str,
        parent_names: Sequence[str],
        parent_hint_key: str,
        raw_bytes: bytes,
        source_disk_path: Optional[str] = None,
    ) -> None:
        name_cf = file_name.casefold()
        if file_name.startswith("~$") or file_name.startswith("."):
            result.ignored_files.append(
                IgnoredFileRecord(source_label, file_name, "Tệp khóa tạm / ẩn Excel (~$)", len(raw_bytes))
            )
            return
        if "_backup_" in name_cf or name_cf in IGNORED_FILENAMES_CF:
            result.ignored_files.append(
                IgnoredFileRecord(source_label, file_name, "File sao lưu / mẫu / báo cáo của tool", len(raw_bytes))
            )
            return

        has_all, present_req, missing_req = has_all_required_sheets_bytes(raw_bytes)
        if not has_all:
            if len(present_req) == 0:
                # Genuine auxiliary workbook (e.g. 2_Danh-sach-viec-doi-so-phut_*.xlsx)
                if parent_hint_key and parent_hint_key not in sibling_hints:
                    h_unit, h_ward = _read_sibling_aux_hint(raw_bytes)
                    if h_unit or h_ward:
                        sibling_hints[parent_hint_key] = (h_unit, h_ward)
                result.ignored_files.append(
                    IgnoredFileRecord(
                        source_label,
                        file_name,
                        "File Excel phụ (không có sheet kê khai 10 biểu VTVL)",
                        len(raw_bytes),
                    )
                )
                return

            # Partial VTVL workbook (has some required sheets, missing others) -> flag ERROR loudly!
            sha = hashlib.sha256(raw_bytes).hexdigest()
            doc_code = _extract_doc_code_from_candidates(file_name, *reversed(parent_names))
            ward, _ = _canonicalize_ward_from_text(" ".join([file_name, *parent_names]))
            raw_candidates.append(
                RawFileRecord(
                    record_id=_next_id(),
                    source_label=source_label,
                    file_name=file_name,
                    doc_code=doc_code,
                    ward=ward,
                    unit_name=extract_unit_name_from_filename(Path(file_name)),
                    sha256=sha,
                    size_bytes=len(raw_bytes),
                    status=RawNormStatus.ERROR,
                    selected=False,
                    note=f"Thiếu {len(missing_req)}/10 sheet bắt buộc: {', '.join(missing_req[:5])}",
                    raw_bytes=raw_bytes if source_disk_path is None else None,
                    source_disk_path=source_disk_path,
                    parent_hint_key=parent_hint_key,
                )
            )
            return

        # All 10 required sheets exist -> run full Step 1 validation in memory!
        sha = hashlib.sha256(raw_bytes).hexdigest()
        doc_code = _extract_doc_code_from_candidates(file_name, *reversed(parent_names))

        try:
            meta = inspect_excel_bytes(raw_bytes, file_name, file_path_str=source_label)
        except Exception as exc:
            ward, _ = _canonicalize_ward_from_text(" ".join([file_name, *parent_names]))
            raw_candidates.append(
                RawFileRecord(
                    record_id=_next_id(),
                    source_label=source_label,
                    file_name=file_name,
                    doc_code=doc_code,
                    ward=ward,
                    unit_name=extract_unit_name_from_filename(Path(file_name)),
                    sha256=sha,
                    size_bytes=len(raw_bytes),
                    status=RawNormStatus.ERROR,
                    selected=False,
                    note=f"Lỗi kiểm tra Bước 1: {exc}",
                    raw_bytes=raw_bytes if source_disk_path is None else None,
                    source_disk_path=source_disk_path,
                    parent_hint_key=parent_hint_key,
                )
            )
            return

        # Extract canonical ward from: (1) A1!C3 unit_name -> (2) filename -> (3) parent folder(s)
        ward, ward_confident = _canonicalize_ward_from_text(meta.unit_name)
        if not ward:
            ward, ward_confident = _canonicalize_ward_from_text(file_name)
        if not ward:
            for p_name in reversed(parent_names):
                w_cand, conf_cand = _canonicalize_ward_from_text(p_name)
                if w_cand:
                    ward, ward_confident = w_cand, conf_cand
                    break

        notes: List[str] = []
        status = RawNormStatus.VALID
        if not doc_code:
            status = RawNormStatus.WARNING
            notes.append("Thiếu Mã hồ sơ trong tên file/thư mục — điền trực tiếp hoặc tra /to-chuc ở Bước 1")
        if expected_period and not periods_match(meta.period_text, expected_period):
            status = RawNormStatus.WARNING
            notes.append(f"Kỳ Excel ('{meta.period_text}') khác Kỳ cấu hình ('{expected_period}')")
        if not ward:
            status = RawNormStatus.WARNING
            notes.append("Chưa nhận diện được Xã/phường — hãy điền cột Xã/phường")
        elif not ward_confident:
            status = RawNormStatus.WARNING
            notes.append("Cần kiểm tra lại dấu tiếng Việt cho Xã/phường")

        raw_candidates.append(
            RawFileRecord(
                record_id=_next_id(),
                source_label=source_label,
                file_name=file_name,
                doc_code=doc_code,
                ward=ward,
                unit_name=meta.unit_name,
                period_text=meta.period_text,
                a1_rows=meta.a1_row_count,
                d2_rows=meta.d2_row_count,
                sha256=sha,
                size_bytes=len(raw_bytes),
                status=status,
                selected=True,
                note="; ".join(notes),
                raw_bytes=raw_bytes if source_disk_path is None else None,
                source_disk_path=source_disk_path,
                parent_hint_key=parent_hint_key,
            )
        )

    def _scan_zip_bytes(zip_bytes: bytes, zip_label: str, depth: int = 0) -> None:
        if depth > 5:
            result.warnings.append(f"Bỏ qua file ZIP lồng quá sâu (>5 tầng): {zip_label}")
            return
        try:
            zf = zipfile.ZipFile(io.BytesIO(zip_bytes), "r")
        except Exception as exc:
            raw_candidates.append(
                RawFileRecord(
                    record_id=_next_id(),
                    source_label=zip_label,
                    file_name=Path(zip_label).name,
                    status=RawNormStatus.ERROR,
                    selected=False,
                    note=f"Không mở được file ZIP (hỏng hoặc có mật khẩu): {exc}",
                )
            )
            return

        with zf:
            # First pass: read sibling auxiliary hints so declaration files in the same subdir can use them
            members = [info for info in zf.infolist() if not info.is_dir()]
            for info in members:
                member_path = _decode_zip_member_name(info).replace("\\", "/")
                if "/__MACOSX/" in f"/{member_path}" or member_path.startswith("__MACOSX/"):
                    continue
                parts = [p for p in member_path.split("/") if p]
                if not parts:
                    continue
                fname = parts[-1]
                parents = parts[:-1]
                parent_key = f"{zip_label}::" + "/".join(parents)
                ext = Path(fname).suffix.lower()

                try:
                    data = zf.read(info)
                except Exception as exc:
                    raw_candidates.append(
                        RawFileRecord(
                            record_id=_next_id(),
                            source_label=f"{zip_label} :: {member_path}",
                            file_name=fname,
                            status=RawNormStatus.ERROR,
                            selected=False,
                            note=f"Lỗi đọc tệp trong ZIP (có thể bị mã hóa mật khẩu): {exc}",
                        )
                    )
                    continue

                if ext == ".zip":
                    _scan_zip_bytes(data, f"{zip_label} :: {member_path}", depth=depth + 1)
                elif ext == ".xlsx":
                    _process_xlsx_entry(
                        source_label=f"{zip_label} :: {member_path}",
                        file_name=fname,
                        parent_names=parents,
                        parent_hint_key=parent_key,
                        raw_bytes=data,
                        source_disk_path=None,
                    )
                elif ext in (".rar", ".7z"):
                    raw_candidates.append(
                        RawFileRecord(
                            record_id=_next_id(),
                            source_label=f"{zip_label} :: {member_path}",
                            file_name=fname,
                            size_bytes=len(data),
                            status=RawNormStatus.ERROR,
                            selected=False,
                            note=f"Phát hiện file nén {ext} lồng trong ZIP — hãy giải nén thành thư mục hoặc nén .zip trước.",
                        )
                    )
                else:
                    result.ignored_files.append(
                        IgnoredFileRecord(
                            f"{zip_label} :: {member_path}",
                            fname,
                            _classify_non_xlsx_reason(fname),
                            len(data),
                        )
                    )

    def _scan_directory(root_dir: Path, display_root: Optional[str] = None) -> None:
        base_label = display_root or root_dir.name
        root_long = _to_long_path_str(root_dir)
        for dirpath, dirnames, filenames in os.walk(root_long):
            dirnames[:] = sorted(d for d in dirnames if not d.startswith(".") and d != "__MACOSX")
            cur_dir = Path(dirpath)
            try:
                rel_dir = os.path.relpath(dirpath, root_long)
            except Exception:
                rel_dir = cur_dir.name
            rel_parts = [] if rel_dir in (".", "") else [p for p in Path(rel_dir).parts if p not in (".", "")]
            parent_key = f"DIR::{os.path.normcase(dirpath)}"

            for fname in sorted(filenames):
                fp = cur_dir / fname
                rel_display = f"{base_label}/" + ("/".join(rel_parts + [fname]))
                ext = Path(fname).suffix.lower()
                if ext == ".zip":
                    try:
                        _scan_zip_bytes(_read_file_long_path(fp), rel_display, depth=0)
                    except Exception as exc:
                        raw_candidates.append(
                            RawFileRecord(
                                record_id=_next_id(),
                                source_label=rel_display,
                                file_name=fname,
                                status=RawNormStatus.ERROR,
                                selected=False,
                                note=f"Không đọc được file ZIP: {exc}",
                            )
                        )
                elif ext in (".rar", ".7z"):
                    _scan_external_archive(fp, rel_display)
                elif ext == ".xlsx":
                    try:
                        data = _read_file_long_path(fp)
                    except Exception as exc:
                        raw_candidates.append(
                            RawFileRecord(
                                record_id=_next_id(),
                                source_label=rel_display,
                                file_name=fname,
                                status=RawNormStatus.ERROR,
                                selected=False,
                                note=f"Không đọc được file Excel: {exc}",
                            )
                        )
                        continue
                    _process_xlsx_entry(
                        source_label=rel_display,
                        file_name=fname,
                        parent_names=[base_label, *rel_parts],
                        parent_hint_key=parent_key,
                        raw_bytes=data,
                        source_disk_path=str(fp),
                    )
                else:
                    try:
                        sz = os.path.getsize(_to_long_path_str(fp))
                    except Exception:
                        sz = 0
                    result.ignored_files.append(
                        IgnoredFileRecord(rel_display, fname, _classify_non_xlsx_reason(fname), sz)
                    )

    def _scan_external_archive(archive_path: Path, display_label: str) -> None:
        tool_kind, tool_exe = _find_external_archive_tool()
        if not tool_kind or not tool_exe:
            raw_candidates.append(
                RawFileRecord(
                    record_id=_next_id(),
                    source_label=display_label,
                    file_name=archive_path.name,
                    status=RawNormStatus.ERROR,
                    selected=False,
                    note=(
                        f"Máy chưa cài 7-Zip/WinRAR để giải nén tự động file '{archive_path.suffix}' — "
                        "hãy giải nén ra thư mục hoặc nén lại .zip rồi chọn lại."
                    ),
                )
            )
            return

        tmp_dir = Path(tempfile.mkdtemp(prefix="vtvl_raw_arch_"))
        temp_extract_dirs.append(tmp_dir)
        try:
            cmd = (
                [tool_exe, "x", "-y", f"-o{tmp_dir}", str(archive_path)]
                if tool_kind == "7z"
                else [tool_exe, "x", "-y", str(archive_path), str(tmp_dir) + os.sep]
            )
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
            if proc.returncode != 0:
                raise RuntimeError((proc.stderr or proc.stdout or f"exit {proc.returncode}").strip()[:200])
            # Load bytes into memory since tmp_dir will be cleaned up after scan
            before_count = len(raw_candidates)
            _scan_directory(tmp_dir, display_root=display_label)
            for rec in raw_candidates[before_count:]:
                if rec.source_disk_path and rec.raw_bytes is None:
                    rec.raw_bytes = _read_file_long_path(Path(rec.source_disk_path))
                    rec.source_disk_path = None
        except Exception as exc:
            raw_candidates.append(
                RawFileRecord(
                    record_id=_next_id(),
                    source_label=display_label,
                    file_name=archive_path.name,
                    status=RawNormStatus.ERROR,
                    selected=False,
                    note=f"Giải nén {archive_path.suffix} thất bại: {exc}",
                )
            )

    try:
        for src in sources:
            p = Path(src)
            if not p.exists():
                result.warnings.append(f"Không tìm thấy nguồn: {p}")
                continue
            if p.is_dir():
                _scan_directory(p)
            elif p.is_file():
                ext = p.suffix.lower()
                if ext == ".zip":
                    _scan_zip_bytes(_read_file_long_path(p), p.name, depth=0)
                elif ext in (".rar", ".7z"):
                    _scan_external_archive(p, p.name)
                elif ext == ".xlsx":
                    data = _read_file_long_path(p)
                    _process_xlsx_entry(
                        source_label=p.name,
                        file_name=p.name,
                        parent_names=[p.parent.name],
                        parent_hint_key=f"DIR::{os.path.normcase(str(p.parent))}",
                        raw_bytes=data,
                        source_disk_path=str(p),
                    )
                else:
                    result.ignored_files.append(
                        IgnoredFileRecord(p.name, p.name, _classify_non_xlsx_reason(p.name), p.stat().st_size)
                    )
    finally:
        for td in temp_extract_dirs:
            shutil.rmtree(td, ignore_errors=True)

    # Apply sibling auxiliary hints (if an auxiliary file appeared AFTER its declaration file in the same folder/ZIP)
    for rec in raw_candidates:
        sib_unit, sib_ward = sibling_hints.get(rec.parent_hint_key, ("", ""))
        if sib_ward and (not rec.ward or "dấu tiếng Việt" in rec.note):
            rec.ward = sib_ward
            if "Chưa nhận diện được Xã/phường" in rec.note or "dấu tiếng Việt" in rec.note:
                # Re-clean note
                parts = [
                    x.strip() for x in rec.note.split(";")
                    if x.strip() and "Xã/phường" not in x
                ]
                rec.note = "; ".join(parts)
                if not rec.note and rec.status == RawNormStatus.WARNING:
                    rec.status = RawNormStatus.VALID
        rec.unit_name = _build_canonical_unit_name(
            raw_unit_name=rec.unit_name,
            doc_code=rec.doc_code,
            ward=rec.ward,
            sibling_unit_name=sib_unit,
            file_name=rec.file_name,
        )

    # SHA-256 Deduplication & Conflict Detection
    final_records: List[RawFileRecord] = []
    by_code: Dict[str, List[RawFileRecord]] = {}
    no_code_recs: List[RawFileRecord] = []
    error_recs: List[RawFileRecord] = []

    for rec in raw_candidates:
        if rec.status == RawNormStatus.ERROR:
            error_recs.append(rec)
        elif rec.doc_code:
            by_code.setdefault(rec.doc_code, []).append(rec)
        else:
            no_code_recs.append(rec)

    # 1. Process coded records
    for code, group in sorted(by_code.items()):
        # Group by SHA-256 inside this doc_code
        by_sha: Dict[str, List[RawFileRecord]] = {}
        for rec in group:
            by_sha.setdefault(rec.sha256, []).append(rec)

        distinct_reps: List[RawFileRecord] = []
        for sha_group in by_sha.values():
            # Pick cleanest/shortest source label as canonical representative
            sha_group.sort(key=lambda r: (len(r.file_name), len(r.source_label), r.source_label))
            rep = sha_group[0]
            if len(sha_group) > 1:
                dups = [d.source_label for d in sha_group[1:]]
                rep.identical_duplicate_count = len(dups)
                rep.identical_duplicate_sources = dups
                dup_note = f"Đã tự gộp {len(dups)} bản sao giống hệt 100% (SHA-256)"
                rep.note = f"{rep.note}; {dup_note}".strip("; ")
            distinct_reps.append(rep)

        if len(distinct_reps) == 1:
            final_records.append(distinct_reps[0])
        else:
            # TRUE CONFLICT: >= 2 DIFFERENT file contents for the SAME doc_code!
            for idx_v, rep in enumerate(distinct_reps, start=1):
                rep.status = RawNormStatus.DUPLICATE_CONFLICT
                rep.selected = False
                rep.conflict_group = code
                conflict_msg = (
                    f"TRÙNG MÃ '{code}' KHÁC NỘI DUNG (Bản {idx_v}/{len(distinct_reps)} | "
                    f"A1={rep.a1_rows}, D2={rep.d2_rows}, {rep.size_bytes // 1024}KB, SHA={rep.short_sha}) "
                    "— BẮT BUỘC tick chọn đúng 1 bản!"
                )
                rep.note = f"{conflict_msg}" + (f" | {rep.note}" if rep.note else "")
                final_records.append(rep)

    # 2. Deduplicate no-code records by SHA-256
    seen_nocode_sha: Dict[str, RawFileRecord] = {}
    for rec in no_code_recs:
        if rec.sha256 and rec.sha256 in seen_nocode_sha:
            rep = seen_nocode_sha[rec.sha256]
            rep.identical_duplicate_count += 1
            rep.identical_duplicate_sources.append(rec.source_label)
        else:
            if rec.sha256:
                seen_nocode_sha[rec.sha256] = rec
            final_records.append(rec)

    # 3. Append error records at the end
    final_records.extend(error_recs)
    result.records = final_records

    log.info("[Chuẩn hóa thô] %s", result.summary_text)
    return result


# ---------------------------------------------------------------------------
# Selection Validation & Byte-for-Byte Export
# ---------------------------------------------------------------------------
def validate_export_selection(records: Sequence[RawFileRecord]) -> Tuple[List[RawFileRecord], List[str]]:
    """Validate selected records before export. Blocks any error record or duplicate doc_code conflict!"""
    selected = [r for r in records if r.selected]
    errors: List[str] = []

    if not selected:
        errors.append("Chưa tick chọn file hợp lệ nào để xuất.")
        return [], errors

    for r in selected:
        if r.status == RawNormStatus.ERROR:
            errors.append(f"File '{r.file_name}' đang ở trạng thái LỖI ({r.note}) — bỏ chọn trước khi xuất.")

    by_code: Dict[str, List[RawFileRecord]] = {}
    for r in selected:
        code = (r.doc_code or "").strip().upper()
        if code:
            by_code.setdefault(code, []).append(r)

    for code, items in sorted(by_code.items()):
        if len(items) > 1:
            names = ", ".join(f"{x.file_name} (SHA:{x.short_sha})" for x in items[:3])
            errors.append(
                f"Mã '{code}' đang được tick chọn {len(items)} bản cùng lúc ({names}) — chỉ được chọn ĐÚNG 1 bản!"
            )

    return selected, errors


def _make_safe_export_filename(file_name: str, doc_code: str, used_names_cf: set) -> str:
    clean_name = re.sub(r'[<>:"/\\|?*]+', "_", Path(file_name).name).strip()
    if not clean_name.lower().endswith(".xlsx"):
        clean_name += ".xlsx"
    # Ensure doc_code is present in filename when doc_code is known so excel_matcher always matches 100%!
    code_up = (doc_code or "").strip().upper()
    if code_up and code_up not in clean_name.upper():
        clean_name = f"{code_up}_{clean_name}"

    if clean_name.casefold() not in used_names_cf:
        used_names_cf.add(clean_name.casefold())
        return clean_name

    stem = Path(clean_name).stem
    idx = 2
    while True:
        cand = f"{stem}_{idx}.xlsx"
        if cand.casefold() not in used_names_cf:
            used_names_cf.add(cand.casefold())
            return cand
        idx += 1


def export_normalized_bundle(
    records: Sequence[RawFileRecord],
    output_dir: str | Path,
    ignored_files: Sequence[IgnoredFileRecord] = (),
    target_new_password: str = "",
    template_mode: str = "ACCOUNT_SETUP",
    logger: Optional[logging.Logger] = None,
) -> RawExportResult:
    """Write byte-for-byte untouched original .xlsx files into `<output_dir>/EXCEL_KE_KHAI/`
    (verifying SHA-256 of EVERY written file!) and create `<output_dir>/DS_TaiKhoan_Chuan.xlsx`.
    """
    log = logger or logging.getLogger("vtvl_auto")
    selected, errors = validate_export_selection(records)
    if errors:
        raise ValueError("Không thể xuất bộ chuẩn:\n- " + "\n- ".join(errors))

    out_root = Path(output_dir).resolve()
    excel_dir = out_root / "EXCEL_KE_KHAI"
    out_root.mkdir(parents=True, exist_ok=True)
    excel_dir.mkdir(parents=True, exist_ok=True)

    # Clean ONLY existing .xlsx files inside EXCEL_KE_KHAI so old runs never pollute this export
    for old_f in list(excel_dir.glob("*.xlsx")):
        if old_f.is_file():
            old_f.unlink()

    used_names_cf: set = set()
    exported_rows: List[Tuple[RawFileRecord, str]] = []
    warnings: List[str] = []

    # Check if any conflict group had 0 selected variants -> warn cleanly (user intentionally skipped)
    all_conflict_codes = {r.conflict_group for r in records if r.conflict_group}
    selected_codes = {(r.doc_code or "").strip().upper() for r in selected if r.doc_code}
    for c_code in sorted(all_conflict_codes - selected_codes):
        warnings.append(f"Mã trùng '{c_code}' chưa chọn bản nào nên đã bỏ qua không xuất.")

    for rec in selected:
        raw_bytes = rec.read_bytes()
        expected_sha = rec.sha256 or hashlib.sha256(raw_bytes).hexdigest()
        dest_name = _make_safe_export_filename(rec.file_name, rec.doc_code, used_names_cf)
        dest_path = excel_dir / dest_name
        dest_path.write_bytes(raw_bytes)

        actual_sha = hashlib.sha256(dest_path.read_bytes()).hexdigest()
        if actual_sha != expected_sha:
            raise IOError(
                f"Kiểm tra toàn vẹn SHA-256 thất bại cho '{dest_name}' "
                f"(mong đợi {expected_sha[:12]}, thực tế {actual_sha[:12]})!"
            )
        exported_rows.append((rec, dest_name))

    # Build clean pastel Account Excel workbook ready for Mode 1 / Mode 2 / Mode 3!
    acct_xlsx = out_root / "DS_TaiKhoan_Chuan.xlsx"
    create_account_template_xlsx(
        acct_xlsx,
        format_rows=max(100, len(exported_rows) + 30),
        template_mode=template_mode,
    )

    wb = openpyxl.load_workbook(acct_xlsx)
    try:
        ws = wb["Mau_Chuan"]
        is_setup_tpl = str(template_mode or "").strip().upper() != "DATA_ENTRY"
        target_pwd_clean = (target_new_password or "").strip()

        for idx, (rec, dest_name) in enumerate(exported_rows, start=1):
            r = idx + 2  # Data starts at row 3
            ws.cell(row=r, column=1, value=idx)
            ws.cell(row=r, column=2, value=(rec.ward or "").strip())
            ws.cell(row=r, column=3, value=(rec.unit_name or "").strip())
            _set_cell_safe(ws, r, 4, (rec.doc_code or "").strip().upper(), force_text=True)
            ws.cell(row=r, column=5, value=dest_name)
            if is_setup_tpl and target_pwd_clean:
                _set_cell_safe(ws, r, 10, target_pwd_clean, force_text=True)

        # Add audit summary sheet 'Bao_Cao_Chuan_Hoa'
        ws_rep = wb.create_sheet(title="Bao_Cao_Chuan_Hoa")
        rep_headers = [
            "STT", "Trạng thái", "Mã hồ sơ", "Xã, phường", "Đơn vị",
            "File xuất (EXCEL_KE_KHAI)", "Số dòng A1", "Số dòng D2",
            "SHA-256 (8 ký tự)", "Bản sao gộp", "Nguồn gốc", "Ghi chú",
        ]
        ws_rep.append(rep_headers)
        hdr_fill = PatternFill(start_color="FCE4EE", end_color="FCE4EE", fill_type="solid")
        hdr_font = Font(name="Calibri", size=10, bold=True, color="831843")
        for c_i in range(1, len(rep_headers) + 1):
            cell = ws_rep.cell(row=1, column=c_i)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for idx, (rec, dest_name) in enumerate(exported_rows, start=1):
            ws_rep.append([
                idx,
                "ĐÃ XUẤT",
                (rec.doc_code or "").strip().upper(),
                rec.ward,
                rec.unit_name,
                dest_name,
                rec.a1_rows,
                rec.d2_rows,
                rec.short_sha,
                rec.identical_duplicate_count,
                rec.source_label,
                rec.note,
            ])

        if ignored_files:
            ws_ign = wb.create_sheet(title="File_Phu_Da_Loai")
            ws_ign.append(["STT", "Tên file", "Lý do loại", "Kích thước (bytes)", "Nguồn gốc"])
            for c_i in range(1, 6):
                cell = ws_ign.cell(row=1, column=c_i)
                cell.fill = hdr_fill
                cell.font = hdr_font
            for idx, ig in enumerate(ignored_files, start=1):
                ws_ign.append([idx, ig.file_name, ig.reason, ig.size_bytes, ig.source_label])
            for c_i, w in enumerate((6, 36, 44, 18, 60), start=1):
                ws_ign.column_dimensions[get_column_letter(c_i)].width = w
            ws_ign.freeze_panes = "A2"

        for c_i, w in enumerate((6, 12, 20, 20, 38, 36, 11, 11, 16, 12, 48, 42), start=1):
            ws_rep.column_dimensions[get_column_letter(c_i)].width = w
        ws_rep.freeze_panes = "A2"

        tmp = acct_xlsx.with_name(f".{acct_xlsx.stem}.tmp.{os.getpid()}.xlsx")
        try:
            wb.save(tmp)
            os.replace(tmp, acct_xlsx)
        finally:
            if tmp.exists():
                try:
                    tmp.unlink()
                except Exception:
                    pass
    finally:
        wb.close()

    skipped = len(records) - len(exported_rows)
    log.info(
        "[Chuẩn hóa thô] Đã xuất %d file gốc nguyên bản (SHA-256 100%%) vào '%s' + tạo '%s' (bỏ qua: %d).",
        len(exported_rows),
        excel_dir,
        acct_xlsx.name,
        skipped,
    )
    return RawExportResult(
        output_dir=out_root,
        excel_dir=excel_dir,
        account_excel_path=acct_xlsx,
        exported_count=len(exported_rows),
        skipped_count=skipped,
        sha256_verified=True,
        warnings=warnings,
    )
