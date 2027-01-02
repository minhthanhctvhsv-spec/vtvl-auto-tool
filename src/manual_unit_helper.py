"""Helper for Mode 2 '+ Thêm đơn vị thủ công' (v2.4.0).

Allows adding or updating a single unit directly from the UI without opening Excel or
manually creating folders / thong_tin.txt:
  - Supports picking a specific .xlsx file OR leaving it blank to auto-scan configured folders
    for the unique 10-sheet declaration .xlsx matching `unit_code`.
  - NEVER guesses if 0 or >= 2 distinct 10-sheet files match `unit_code`.
  - Writes clean atomic 3-line (2 cấp) or 4-line (3 cấp) thong_tin.txt + untouched copy of .xlsx.
  - Immediately validates via `validate_unit_folder()` and rolls back if a brand-new folder fails.
  - Optionally reverse-syncs updated credentials into the linked Account Excel workbook.
"""
from __future__ import annotations

import hashlib
import logging
import os
import shutil
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from .account_excel_store import AccountExcelStore
from .constants import FILE_UNIT_INFO_DEFAULT
from .excel_matcher import (
    IGNORED_FILENAMES_CF,
    _find_existing_folder_for_code,
    extract_unit_code_from_filename,
    make_unit_folder_name,
)
from .models import UnitInput
from .validator import (
    has_all_required_sheets,
    parse_credentials_line,
    validate_unit_folder,
)


def extract_doc_code_from_excel_filename(file_path_or_name: str) -> str:
    """Extract canonical uppercase VTVL unit code from an Excel path/filename, or ''."""
    if not file_path_or_name:
        return ""
    return extract_unit_code_from_filename(Path(file_path_or_name).name)


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def find_single_excel_for_doc_code(
    doc_code: str,
    search_dirs: Sequence[str | Path],
) -> Path:
    """Recursively scan `search_dirs` for a unique 10-sheet VTVL declaration .xlsx matching `doc_code`.

    - Deduplicates identical copies (same SHA-256) automatically.
    - Ignores ~$* lock files, backups, tool templates/reports, and non-10-sheet auxiliary .xlsx files.
    - Raises FileNotFoundError if 0 valid files found.
    - Raises ValueError if >= 2 DIFFERENT 10-sheet files match `doc_code` (never guesses!).
    """
    code_up = (doc_code or "").strip().upper()
    if not code_up:
        raise ValueError("Chưa nhập Mã hồ sơ / Mã đơn vị để tự tìm file Excel kê khai.")

    existing_dirs: List[Path] = []
    seen_dir_keys: set = set()
    for d in search_dirs:
        if not d:
            continue
        p = Path(d)
        if p.exists() and p.is_dir():
            resolved = p.resolve()
            key = os.path.normcase(str(resolved))
            if key not in seen_dir_keys:
                seen_dir_keys.add(key)
                existing_dirs.append(resolved)

    if not existing_dirs:
        raise FileNotFoundError(
            "Không có thư mục nào để tự quét file Excel kê khai. "
            "Hãy bấm 'Chọn tệp...' để chọn trực tiếp file .xlsx hoặc cấu hình Thư mục Excel kê khai."
        )

    matches_by_sha: Dict[str, Path] = {}
    for root in existing_dirs:
        for fp in sorted(root.rglob("*.xlsx")):
            name = fp.name
            name_cf = name.casefold()
            if name.startswith("~$") or name.startswith("."):
                continue
            if "_backup_" in name_cf or name_cf in IGNORED_FILENAMES_CF:
                continue
            found_code = extract_unit_code_from_filename(name)
            if found_code != code_up:
                continue
            ok_10, _present, _missing = has_all_required_sheets(fp)
            if not ok_10:
                continue
            try:
                sha = _sha256_file(fp)
            except Exception:
                continue
            matches_by_sha.setdefault(sha, fp.resolve())

    if len(matches_by_sha) == 0:
        dirs_txt = "; ".join(str(d) for d in existing_dirs[:3])
        raise FileNotFoundError(
            f"Không tìm thấy file Excel 10 biểu nào có mã '{code_up}' trong: {dirs_txt}.\n"
            "Hãy bấm 'Chọn tệp...' để chọn trực tiếp file .xlsx kê khai của đơn vị này."
        )

    if len(matches_by_sha) > 1:
        paths_txt = "\n- ".join(str(p) for p in list(matches_by_sha.values())[:5])
        raise ValueError(
            f"Tìm thấy {len(matches_by_sha)} file Excel 10 biểu KHÁC NỘI DUNG cùng mang mã '{code_up}':\n"
            f"- {paths_txt}\n\n"
            "Tool không tự chọn bừa để tránh sai dữ liệu — hãy bấm 'Chọn tệp...' để chỉ định đúng 1 file."
        )

    return next(iter(matches_by_sha.values()))


def create_or_update_manual_unit(
    unit_code: str,
    secretary_user: str,
    secretary_pwd: str,
    unit_user: str,
    unit_pwd: str,
    target_root_dir: str | Path,
    hierarchy_levels: int = 2,
    upper_secretary_line: str = "",
    excel_file_path: str = "",
    auto_search_dirs: Sequence[str | Path] = (),
    expected_period: str = "",
    sync_account_excel_path: str = "",
    logger: Optional[logging.Logger] = None,
) -> Tuple[UnitInput, int]:
    """Create or update a clean validated unit folder and optionally sync credentials back to Account Excel.

    Returns `(validated_UnitInput, synced_account_excel_row_count)`.
    """
    log = logger or logging.getLogger("vtvl_auto")

    # 1. Resolve unit_code (auto-extract from chosen Excel filename if user left code blank)
    code = (unit_code or "").strip().upper()
    picked_excel_str = (excel_file_path or "").strip()
    if not code and picked_excel_str:
        code = extract_doc_code_from_excel_filename(picked_excel_str)

    if not code or "|" in code or any(ch.isspace() for ch in code):
        raise ValueError(
            "Mã đơn vị / Mã hồ sơ không hợp lệ (không được để trống, không chứa khoảng trắng hoặc dấu '|')."
        )

    sec_u = (secretary_user or "").strip()
    sec_p = (secretary_pwd or "").strip()
    uni_u = (unit_user or "").strip()
    uni_p = (unit_pwd or "").strip()

    if not sec_u or not sec_p:
        raise ValueError("Vui lòng nhập đầy đủ TK Bí thư và MK Bí thư.")
    if not uni_u or not uni_p:
        raise ValueError("Vui lòng nhập đầy đủ TK Nhập liệu và MK Nhập liệu.")
    if any("|" in x for x in (sec_u, sec_p, uni_u, uni_p)):
        raise ValueError("Tài khoản và mật khẩu không được chứa ký tự '|'.")

    levels = 3 if int(hierarchy_levels) == 3 else 2
    upper_line_clean = ""
    if levels == 3:
        raw_up = (upper_secretary_line or "").strip()
        if not raw_up:
            raise ValueError("Đang ở chế độ 3 cấp — vui lòng nhập TK | MK Bí thư Cấp trên (Tỉnh).")
        parsed_up = parse_credentials_line(raw_up, "TK Bí thư Cấp trên (3 cấp)")
        upper_line_clean = f"{parsed_up.username} | {parsed_up.password}"

    # 2. Resolve Excel declaration file (direct pick OR auto-scan)
    if picked_excel_str:
        src_xlsx = Path(picked_excel_str).resolve()
        if not src_xlsx.exists() or not src_xlsx.is_file():
            raise FileNotFoundError(f"Không tìm thấy file Excel đã chọn: {src_xlsx}")
        if src_xlsx.suffix.lower() != ".xlsx":
            raise ValueError(f"Chỉ hỗ trợ file Excel .xlsx (đã chọn: {src_xlsx.name}).")
    else:
        src_xlsx = find_single_excel_for_doc_code(code, auto_search_dirs)

    # 3. Create or update unit folder cleanly inside target_root_dir
    root = Path(target_root_dir).resolve()
    root.mkdir(parents=True, exist_ok=True)
    existing_folder = _find_existing_folder_for_code(root, code)
    created_new_folder = existing_folder is None
    unit_folder = existing_folder if existing_folder is not None else (root / make_unit_folder_name(code))
    unit_folder.mkdir(parents=True, exist_ok=True)

    # Backup existing thong_tin.txt in memory in case validation fails on an existing folder
    txt_path = unit_folder / FILE_UNIT_INFO_DEFAULT
    old_txt_bytes = txt_path.read_bytes() if txt_path.exists() else None

    try:
        if levels == 3:
            content = (
                f"{upper_line_clean}\n"
                f"{sec_u} | {sec_p}\n"
                f"{uni_u} | {uni_p}\n"
                f"{code}\n"
            )
        else:
            content = (
                f"{sec_u} | {sec_p}\n"
                f"{uni_u} | {uni_p}\n"
                f"{code}\n"
            )

        tmp_txt = txt_path.with_suffix(".txt.tmp")
        tmp_txt.write_text(content, encoding="utf-8")
        os.replace(tmp_txt, txt_path)

        # Ensure only ONE .txt file exists inside this folder
        for other_txt in list(unit_folder.glob("*.txt")):
            if other_txt.resolve() != txt_path.resolve():
                try:
                    other_txt.unlink()
                except Exception:
                    pass

        # Copy untouched original .xlsx (ensure filename carries unit_code if missing, never modifies bytes)
        dest_xlsx = unit_folder / src_xlsx.name
        if src_xlsx.resolve() != dest_xlsx.resolve():
            for old_xlsx in list(unit_folder.glob("*.xlsx")):
                if old_xlsx.resolve() != dest_xlsx.resolve():
                    try:
                        old_xlsx.unlink()
                    except Exception:
                        pass
            shutil.copy2(src_xlsx, dest_xlsx)

        # 4. Strict Step 1 validation immediately!
        unit_input = validate_unit_folder(
            unit_folder,
            expected_period=expected_period,
            hierarchy_levels=levels,
        )
    except Exception:
        if created_new_folder:
            shutil.rmtree(unit_folder, ignore_errors=True)
        elif old_txt_bytes is not None:
            try:
                txt_path.write_bytes(old_txt_bytes)
            except Exception:
                pass
        raise

    # 5. Optional reverse-sync into linked Account Excel workbook
    synced_rows = 0
    acc_excel_str = (sync_account_excel_path or "").strip()
    if acc_excel_str and Path(acc_excel_str).exists():
        store = AccountExcelStore(acc_excel_str, logger=log, create_backup=True)
        synced_rows = store.update_credentials_by_doc_code(
            doc_code=code,
            pheduyet_username=sec_u,
            pheduyet_password=sec_p,
            kekhai_username=uni_u,
            kekhai_password=uni_p,
        )

    log.info(
        "[Thêm thủ công] Đã nạp đơn vị '%s' (%s) từ '%s' → '%s' (đồng bộ ngược Excel: %d dòng).",
        unit_input.unit_code,
        unit_input.excel_meta.unit_name,
        src_xlsx.name,
        unit_folder.name,
        synced_rows,
    )
    return unit_input, synced_rows
