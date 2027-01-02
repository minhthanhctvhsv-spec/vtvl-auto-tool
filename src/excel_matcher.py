"""Auto-matcher linking local Account Excel rows against an unordered folder of declaration .xlsx files.

Safety rules (PA1):
  - Recursively scans source folder, skipping Excel temp locks ('~$*'), backups ('*_backup_*'),
    the account workbook itself, and report outputs ('ket_qua.xlsx', 'doi_soat_ghep_file.xlsx').
  - Extracts exact VTVL unit code (CP-..., QH-..., MT-..., Đ-..., D-...) from filename.
  - NEVER picks arbitrarily when >= 2 files share the same unit code -> reports DUPLICATE_EXCEL.
  - Materializes clean, idempotent unit folders in DU_LIEU/ named '<UNIT_CODE>_<SafeUnitName>'
    containing thong_tin.txt (3 lines if use_secretary=True, 2 lines if False) + exactly ONE .xlsx.
"""
from __future__ import annotations

import logging
import os
import re
import shutil
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set, Tuple

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from .account_excel_store import AccountExcelStore, _norm_header
from .account_models import AccountRow, MatchItem, MatchReport, MatchStatus
from .constants import FILE_UNIT_INFO_DEFAULT
from .validator import (
    UNIT_CODE_REGEX,
    has_all_required_sheets,
    parse_credentials_line,
    strip_vietnamese_accents,
)

IGNORED_FILENAMES_CF = frozenset({
    "ket_qua.xlsx",
    "doi_soat_ghep_file.xlsx",
    "vtvl_sheet_mau.xlsx",
    "vtvl_mau_doimk_toantrinh_cd1_3.xlsx",
    "vtvl_mau_nhaplieu_cd2.xlsx",
    "ds_taikhoan_chuan.xlsx",
})


def extract_unit_code_from_filename(file_name: str) -> str:
    """Extract canonical uppercase unit code from a declaration .xlsx filename, or '' if absent.

    Always strips the file extension (.xlsx/.xls/.zip/.txt) first so codes directly before '.xlsx'
    (e.g. 'MT-T01X10126.00.xlsx') NEVER swallow '.XLSX' into the matched unit code!
    """
    raw = (file_name or "").strip()
    if not raw:
        return ""
    stem = re.sub(r"\.(?:xlsx|xls|xlsm|xlsb|zip|rar|7z|txt|pdf|docx?)$", "", raw, flags=re.IGNORECASE)
    m = UNIT_CODE_REGEX.search(stem)
    if not m:
        return ""
    return m.group(0).strip().upper()


def _sanitize_folder_slug(text: str, max_len: int = 40) -> str:
    ascii_txt = strip_vietnamese_accents(text or "")
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", ascii_txt).strip("_")
    return cleaned[:max_len].strip("_")


def make_unit_folder_name(unit_code: str, unit_name: str = "") -> str:
    code_safe = re.sub(r'[<>:"/\\|?*]+', "_", unit_code.strip().upper())
    slug = _sanitize_folder_slug(unit_name)
    return f"{code_safe}_{slug}" if slug else code_safe


def scan_declaration_excels(
    excel_source_dir: str | Path,
    exclude_paths: Optional[Sequence[Path]] = None,
) -> Tuple[Dict[str, List[Path]], List[Path]]:
    """Recursively scan `excel_source_dir` for declaration .xlsx files.

    Returns `(by_code, no_code_files)` where `by_code` maps uppercase unit_code -> sorted list of Paths.
    """
    src_dir = Path(excel_source_dir).resolve()
    if not src_dir.exists() or not src_dir.is_dir():
        raise FileNotFoundError(f"Không tìm thấy thư mục chứa file Excel kê khai: {src_dir}")

    excluded_resolved: Set[Path] = set()
    for p in exclude_paths or ():
        try:
            excluded_resolved.add(Path(p).resolve())
        except Exception:
            pass

    by_code: Dict[str, List[Path]] = {}
    no_code_files: List[Path] = []

    for f in sorted(src_dir.rglob("*.xlsx")):
        name = f.name
        name_cf = name.casefold()
        if name.startswith("~$") or name.startswith("."):
            continue
        if "_backup_" in name_cf or name_cf in IGNORED_FILENAMES_CF:
            continue
        try:
            resolved = f.resolve()
        except Exception:
            resolved = f
        if resolved in excluded_resolved:
            continue

        code = extract_unit_code_from_filename(name)
        if not code:
            no_code_files.append(resolved)
        else:
            by_code.setdefault(code, []).append(resolved)

    # Smart 10-sheet structural filter for duplicate codes (v2.4.0):
    # If a folder contains BOTH a real 10-sheet VTVL declaration file AND an auxiliary .xlsx
    # sharing the same unit code (e.g. '2_Danh-sach-viec-doi-so-phut_MT-T01X....xlsx'),
    # keep ONLY the real 10-sheet declaration file(s). If >= 2 genuine 10-sheet files share
    # the same code, STILL return all of them so DUPLICATE_EXCEL blocks ambiguity!
    for code, files in list(by_code.items()):
        if len(files) > 1:
            valid_10 = [fp for fp in files if has_all_required_sheets(fp)[0]]
            if valid_10:
                by_code[code] = valid_10

    return by_code, no_code_files


def reconcile_accounts_with_excels(
    account_excel_path: str | Path,
    excel_source_dir: str | Path,
    use_secretary: bool = True,
    sheet_name: Optional[str] = None,
    filter_ward: Optional[str] = None,
    logger: Optional[logging.Logger] = None,
) -> MatchReport:
    """Reconcile rows in the local Account Excel against all .xlsx files in `excel_source_dir`."""
    store = AccountExcelStore(account_excel_path, logger=logger, create_backup=False)
    _resolved_sheet, rows = store.load_rows(sheet_name)

    by_code, no_code_files = scan_declaration_excels(
        excel_source_dir,
        exclude_paths=[Path(account_excel_path)],
    )

    report = MatchReport(
        account_excel_path=str(Path(account_excel_path).resolve()),
        excel_source_dir=str(Path(excel_source_dir).resolve()),
        use_secretary=use_secretary,
    )

    # Pre-index commune pheduyet effective passwords so even if a sibling row lacked it, we resolve cleanly
    bt_pwd_by_user: Dict[str, str] = {}
    for row in rows:
        if row.pheduyet_username and row.effective_pheduyet_password:
            bt_pwd_by_user.setdefault(row.pheduyet_username.casefold(), row.effective_pheduyet_password)

    fw_norm = _norm_header(filter_ward)
    used_codes: Set[str] = set()

    for row in rows:
        if fw_norm and fw_norm not in _norm_header(row.ward):
            continue

        code = (row.doc_code or "").strip().upper()
        # Fallback: extract unit code from column E (Tên file) if column D was empty
        if not code and row.file_name:
            code = extract_unit_code_from_filename(row.file_name)

        kk_user = row.kekhai_username.strip()
        kk_pwd = row.effective_kekhai_password
        bt_user = row.pheduyet_username.strip()
        bt_pwd = row.effective_pheduyet_password or bt_pwd_by_user.get(bt_user.casefold(), "")

        if not code:
            report.missing_doc_code.append(
                MatchItem(
                    status=MatchStatus.MISSING_DOC_CODE,
                    row_index=row.row_index,
                    ward=row.ward,
                    unit_name=row.unit_name,
                    kekhai_username=kk_user,
                    pheduyet_username=bt_user,
                    note="Thiếu Mã hồ sơ (cột D) — chạy 'Lấy Mã cơ quan (/to-chuc)' hoặc điền cột D.",
                )
            )
            continue

        used_codes.add(code)

        # Always check file presence & duplicates FIRST so users in Mode 3 can validate their
        # unordered .xlsx folder EVEN BEFORE running Phase 1–2 to fetch/change passwords!
        matched_files = by_code.get(code, [])
        if len(matched_files) == 0:
            report.missing_excel.append(
                MatchItem(
                    status=MatchStatus.MISSING_EXCEL,
                    row_index=row.row_index,
                    ward=row.ward,
                    unit_name=row.unit_name,
                    doc_code=code,
                    kekhai_username=kk_user,
                    pheduyet_username=bt_user,
                    note=f"Không tìm thấy file .xlsx nào có mã '{code}' trong thư mục nguồn.",
                )
            )
            continue

        if len(matched_files) > 1:
            report.duplicate_excel.append(
                MatchItem(
                    status=MatchStatus.DUPLICATE_EXCEL,
                    row_index=row.row_index,
                    ward=row.ward,
                    unit_name=row.unit_name,
                    doc_code=code,
                    kekhai_username=kk_user,
                    pheduyet_username=bt_user,
                    excel_files=[str(p) for p in matched_files],
                    note=f"Phát hiện {len(matched_files)} file .xlsx trùng mã '{code}': "
                    + ", ".join(p.name for p in matched_files[:4]),
                )
            )
            continue

        missing_creds_reasons: List[str] = []
        if not kk_user:
            missing_creds_reasons.append("thiếu TK nhập liệu")
        if not kk_pwd:
            missing_creds_reasons.append("thiếu MK nhập liệu")
        if use_secretary:
            if not bt_user:
                missing_creds_reasons.append("thiếu TK bí thư")
            if not bt_pwd:
                missing_creds_reasons.append("thiếu MK bí thư")

        if missing_creds_reasons:
            report.missing_credentials.append(
                MatchItem(
                    status=MatchStatus.MISSING_CREDENTIALS,
                    row_index=row.row_index,
                    ward=row.ward,
                    unit_name=row.unit_name,
                    doc_code=code,
                    kekhai_username=kk_user,
                    kekhai_password=kk_pwd,
                    pheduyet_username=bt_user,
                    pheduyet_password=bt_pwd,
                    excel_files=[str(matched_files[0])],
                    note=f"Đã khớp file '{matched_files[0].name}', chờ TK/MK ("
                    + ", ".join(missing_creds_reasons)
                    + ") — chạy Chế độ 1 hoặc Toàn trình để lấy/đổi MK.",
                )
            )
            continue

        report.matched.append(
            MatchItem(
                status=MatchStatus.MATCHED,
                row_index=row.row_index,
                ward=row.ward,
                unit_name=row.unit_name,
                doc_code=code,
                kekhai_username=kk_user,
                kekhai_password=kk_pwd,
                pheduyet_username=bt_user,
                pheduyet_password=bt_pwd,
                excel_files=[str(matched_files[0])],
                note=f"Khớp file '{matched_files[0].name}'",
            )
        )

    # Extra files whose code did not match any row in the Excel
    for code, files in sorted(by_code.items()):
        if code not in used_codes:
            for fp in files:
                report.extra_excel.append(
                    MatchItem(
                        status=MatchStatus.EXTRA_EXCEL,
                        doc_code=code,
                        excel_files=[str(fp)],
                        note=f"File dư không có trong danh sách Excel tài khoản: {fp.name}",
                    )
                )

    for fp in no_code_files:
        report.no_code_excel.append(
            MatchItem(
                status=MatchStatus.NO_CODE_EXCEL,
                excel_files=[str(fp)],
                note=f"Tên file không chứa Mã hồ sơ hợp lệ: {fp.name}",
            )
        )

    return report


def _find_existing_folder_for_code(du_lieu_root: Path, unit_code: str) -> Optional[Path]:
    """Find an existing subfolder in DU_LIEU already assigned to `unit_code` to prevent duplicate folders."""
    code_up = unit_code.strip().upper()
    if not du_lieu_root.exists():
        return None
    for child in sorted(du_lieu_root.iterdir()):
        if not child.is_dir():
            continue
        if child.name.upper().startswith(code_up + "_") or child.name.upper() == code_up:
            return child
        # Also check thong_tin.txt inside existing folder
        info_txt = child / FILE_UNIT_INFO_DEFAULT
        if info_txt.exists():
            try:
                lines = [ln.strip() for ln in info_txt.read_text(encoding="utf-8-sig").splitlines() if ln.strip()]
                if lines and lines[-1].upper() == code_up:
                    return child
            except Exception:
                pass
    return None


def materialize_du_lieu(
    report: MatchReport,
    du_lieu_dir: str | Path,
    logger: Optional[logging.Logger] = None,
    hierarchy_levels: int = 2,
    upper_secretary_line: str = "",
) -> List[Path]:
    """Generate/update clean unit subfolders inside `du_lieu_dir` for every MATCHED unit.

    Idempotent: updates existing folder for the same unit_code instead of creating duplicates.
    Ensures each unit folder has exactly ONE .xlsx and a clean thong_tin.txt:
      - 2 cấp (default): 3 lines (Bí thư | MK, Nhập liệu | MK, Mã đơn vị)
      - 3 cấp: 4 lines (Bí thư Cấp trên | MK, Bí thư Cấp dưới | MK, Nhập liệu | MK, Mã đơn vị)
    """
    log = logger or logging.getLogger("vtvl_auto")
    levels = 3 if int(hierarchy_levels) == 3 else 2
    upper_creds_clean = ""
    if levels == 3:
        raw_up = (upper_secretary_line or "").strip()
        if not raw_up:
            raise ValueError(
                "Đang chọn chế độ '3 cấp' nhưng chưa nhập tài khoản Bí thư Cấp trên (Tỉnh) theo định dạng 'TK | MK'!"
            )
        parsed_up = parse_credentials_line(raw_up, "TK Bí thư Cấp trên (Tỉnh)")
        upper_creds_clean = f"{parsed_up.username} | {parsed_up.password}"

    root = Path(du_lieu_dir).resolve()
    root.mkdir(parents=True, exist_ok=True)
    created_folders: List[Path] = []

    for item in report.matched:
        if not item.excel_files:
            continue
        src_xlsx = Path(item.excel_files[0])
        if not src_xlsx.exists():
            continue

        existing = _find_existing_folder_for_code(root, item.doc_code)
        unit_folder = existing if existing is not None else (root / make_unit_folder_name(item.doc_code, item.unit_name))
        unit_folder.mkdir(parents=True, exist_ok=True)

        # Write thong_tin.txt (4 lines for 3 cấp, 3 lines for 2 cấp)
        if levels == 3:
            content = (
                f"{upper_creds_clean}\n"
                f"{item.pheduyet_username} | {item.pheduyet_password}\n"
                f"{item.kekhai_username} | {item.kekhai_password}\n"
                f"{item.doc_code}\n"
            )
        else:
            content = (
                f"{item.pheduyet_username} | {item.pheduyet_password}\n"
                f"{item.kekhai_username} | {item.kekhai_password}\n"
                f"{item.doc_code}\n"
            )

        txt_path = unit_folder / FILE_UNIT_INFO_DEFAULT
        tmp_txt = txt_path.with_suffix(".txt.tmp")
        tmp_txt.write_text(content, encoding="utf-8")
        os.replace(tmp_txt, txt_path)

        # Remove any stale old .xlsx inside this unit folder if filename differs, then copy new .xlsx
        dest_xlsx = unit_folder / src_xlsx.name
        for old_xlsx in list(unit_folder.glob("*.xlsx")):
            try:
                if old_xlsx.resolve() != dest_xlsx.resolve():
                    old_xlsx.unlink()
            except Exception:
                pass
        if src_xlsx.resolve() != dest_xlsx.resolve():
            shutil.copy2(src_xlsx, dest_xlsx)

        item.materialized_folder = str(unit_folder)
        created_folders.append(unit_folder)

    log.info(
        "[Ghép DU_LIEU] Đã đồng bộ %d thư mục đơn vị vào '%s' (%s).",
        len(created_folders),
        root,
        report.summary_text,
    )
    return created_folders


def export_match_report_xlsx(report: MatchReport, dest_path: str | Path) -> Path:
    """Export reconciliation details (Khớp / Thiếu file / Trùng file / Thiếu TK-MK / File dư) to Excel."""
    dest = Path(dest_path).resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Doi_Soat_Ghep_File"

    headers = ["STT", "Trạng thái", "Hàng Excel", "Xã, phường", "Đơn vị", "Mã hồ sơ", "TK nhập liệu", "TK bí thư", "File Excel kê khai", "Thư mục DU_LIEU", "Ghi chú"]
    ws.append(headers)
    hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    hdr_font = Font(bold=True, color="FFFFFF")
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = hdr_fill
        cell.font = hdr_font

    status_vn = {
        MatchStatus.MATCHED: "KHỚP",
        MatchStatus.MISSING_EXCEL: "THIẾU FILE EXCEL",
        MatchStatus.DUPLICATE_EXCEL: "TRÙNG ≥2 FILE EXCEL",
        MatchStatus.MISSING_DOC_CODE: "THIẾU MÃ HỒ SƠ",
        MatchStatus.MISSING_CREDENTIALS: "THIẾU TK/MK",
        MatchStatus.EXTRA_EXCEL: "FILE EXCEL DƯ",
        MatchStatus.NO_CODE_EXCEL: "FILE KHÔNG CÓ MÃ",
    }

    all_items = (
        report.matched
        + report.missing_excel
        + report.duplicate_excel
        + report.missing_doc_code
        + report.missing_credentials
        + report.extra_excel
        + report.no_code_excel
    )
    for idx, it in enumerate(all_items, start=1):
        ws.append(
            [
                idx,
                status_vn.get(it.status, it.status.value),
                it.row_index or "",
                it.ward,
                it.unit_name,
                it.doc_code,
                it.kekhai_username,
                it.pheduyet_username,
                " ; ".join(Path(p).name for p in it.excel_files),
                Path(it.materialized_folder).name if it.materialized_folder else "",
                it.note,
            ]
        )

    widths = [6, 22, 11, 20, 32, 24, 24, 22, 36, 30, 48]
    for c_i, w in enumerate(widths, start=1):
        from openpyxl.utils import get_column_letter
        ws.column_dimensions[get_column_letter(c_i)].width = w
    ws.freeze_panes = "A2"

    tmp = dest.with_name(f".{dest.stem}.tmp.{os.getpid()}.xlsx")
    try:
        wb.save(tmp)
        os.replace(tmp, dest)
    finally:
        wb.close()
        if tmp.exists():
            try:
                tmp.unlink()
            except Exception:
                pass
    return dest
