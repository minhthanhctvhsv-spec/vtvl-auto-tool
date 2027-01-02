"""Comprehensive test suite for VTVL Auto Tool v2.4.0:
1. Offline Raw Data Normalizer (nested ZIP, long paths, 10-sheet filter, SHA-256 dedup & conflict guard,
   Hanoi 126 diacritic restoration + non-Hanoi Unicode fallback, byte-for-byte SHA-256 export).
2. excel_matcher 10-sheet structural filter alongside auxiliary .xlsx files.
3. Mode 1 selected-row rerun (including already-SUCCESS rows, PHEDUYET_ONLY, KEKHAI_ONLY, skip_temp_pwd, excluded rows).
4. Mode 2 '+ Thêm đơn vị thủ công' (direct pick + auto-code, blank-file folder scan, conflict guard, 3-tier, reverse-sync).
5. Sidebar pastel-pink UI + 4 pages + SettingsDialog + Mode1RunSelectedDialog + ManualUnitDialog + collapsible log.
"""
from __future__ import annotations

import hashlib
import io
import logging
import os
import zipfile
from pathlib import Path
from unittest.mock import MagicMock

import openpyxl
import pytest

from src.account_excel_store import AccountExcelStore, create_account_template_xlsx
from src.account_models import (
    AccountProcessStatus,
    PasswordChangeResult,
    WebAccountStatus,
    WebUserRow,
)
from src.account_workflow import AccountWorkflowEngine
from src.constants import AppMode, REQUIRED_EXCEL_SHEETS
from src.excel_matcher import reconcile_accounts_with_excels
from src.manual_unit_helper import (
    create_or_update_manual_unit,
    extract_doc_code_from_excel_filename,
    find_single_excel_for_doc_code,
)
from src.models import RunConfig
from src.raw_normalizer import (
    RawNormStatus,
    export_normalized_bundle,
    scan_raw_sources,
    validate_export_selection,
)
from tests.test_validator import create_valid_workbook as create_valid_excel


def _make_10sheet_bytes(tmp_path: Path, name: str, unit_name: str, extra_a1_rows: int = 1) -> bytes:
    p = tmp_path / name
    create_valid_excel(p, unit_name=unit_name)
    if extra_a1_rows > 1:
        wb = openpyxl.load_workbook(p)
        ws = wb["1. A1_NhiemVu"]
        for i in range(2, extra_a1_rows + 1):
            ws.cell(row=2 + i, column=1, value=i)
            ws.cell(row=2 + i, column=3, value=unit_name)
            ws.cell(row=2 + i, column=5, value="01/10/2025–30/09/2026")
        wb.save(p)
        wb.close()
    return p.read_bytes()


def _make_aux_xlsx_bytes(header_text: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DanhSachViec"
    ws["A1"] = "BẢNG TỔNG HỢP CÔNG VIỆC"
    ws["A2"] = header_text
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _make_partial_broken_xlsx_bytes() -> bytes:
    wb = openpyxl.Workbook()
    wb.active.title = REQUIRED_EXCEL_SHEETS[0]
    wb.create_sheet(REQUIRED_EXCEL_SHEETS[1])
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


# =====================================================================
# 1. Raw Data Normalizer Tests (100% Offline, Deterministic, SHA-256)
# =====================================================================
def test_raw_normalizer_nested_zip_aux_filter_dedup_conflict_and_byte_exact_export(tmp_path: Path):
    work = tmp_path / "build"
    work.mkdir()

    b_ungthien = _make_10sheet_bytes(work, "ungthien.xlsx", "Mặt trận Tổ quốc cấp xã", extra_a1_rows=2)
    b_quangoai_v1 = _make_10sheet_bytes(work, "qo1.xlsx", "Ủy ban Mặt trận Tổ quốc Việt Nam xã Quảng Oai", extra_a1_rows=1)
    b_quangoai_v2 = _make_10sheet_bytes(work, "qo2.xlsx", "Ủy ban Mặt trận Tổ quốc Việt Nam xã Quảng Oai", extra_a1_rows=3)
    b_bacninh = _make_10sheet_bytes(work, "bn.xlsx", "Ủy ban nhân dân xã Tân Lập", extra_a1_rows=1)
    b_aux_ungthien = _make_aux_xlsx_bytes("Ủy ban Mặt trận Tổ quốc Việt Nam xã Ứng Thiên — Gói 2")
    b_broken = _make_partial_broken_xlsx_bytes()

    # Create an inner nested ZIP holding an IDENTICAL duplicate of Ung Thien + non-Hanoi province file
    nested_buf = io.BytesIO()
    with zipfile.ZipFile(nested_buf, "w", zipfile.ZIP_DEFLATED) as nzf:
        nzf.writestr("sub/copy_MT-T01X10369.00_xa-Ung-Thien.xlsx", b_ungthien)
        nzf.writestr("tinh_khac/UBND_CP-T27X00001.00_xa_Tan_Lap.xlsx", b_bacninh)

    # Outer ZIP simulating boss's messy package (deep path, .docx, aux 2_Danh-sach, broken workbook, nested ZIP, conflict v1)
    outer_zip = tmp_path / "Goi_Tho_1.zip"
    deep_prefix = "Goi_Tong_Hop/" + ("thu_muc_con_rat_dai_" * 4) + "/01_MTTQ-xa-Ung-Thien/"
    with zipfile.ZipFile(outer_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(deep_prefix + "1_Huong-dan.docx", b"DOCX_DUMMY")
        zf.writestr(deep_prefix + "2_Danh-sach-viec-doi-so-phut_MT-T01X10369.00.xlsx", b_aux_ungthien)
        zf.writestr(deep_prefix + "3_TAI-LEN_MT-T01X10369.00_MTTQ-xa-Ung-Thien.xlsx", b_ungthien)
        zf.writestr("02_Quang-Oai/3_TAI-LEN_MT-T01X09619.00_MTTQ-xa-Quang-Oai.xlsx", b_quangoai_v1)
        zf.writestr("03_Broken/MT-T01X99999.00_thieu_sheet.xlsx", b_broken)
        zf.writestr("nested_pack.zip", nested_buf.getvalue())

    # Second messy folder containing DIFFERENT v2 of Quảng Oai -> MUST trigger DUPLICATE_CONFLICT!
    extra_dir = tmp_path / "ThuMuc_BoSung"
    extra_dir.mkdir()
    (extra_dir / "3_TAI-LEN_MT-T01X09619.00_MTTQ-xa-Quang-Oai_BAN_MOI.xlsx").write_bytes(b_quangoai_v2)
    (extra_dir / "ghi_chu.pdf").write_bytes(b"%PDF-1.4")

    scan = scan_raw_sources([outer_zip, extra_dir], expected_period="Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026")

    # Auxiliary files (.docx, .pdf, 2_Danh-sach-viec-*.xlsx) separated cleanly!
    ign_names = {ig.file_name for ig in scan.ignored_files}
    assert "1_Huong-dan.docx" in ign_names
    assert "ghi_chu.pdf" in ign_names
    assert "2_Danh-sach-viec-doi-so-phut_MT-T01X10369.00.xlsx" in ign_names

    by_code = {}
    for r in scan.records:
        by_code.setdefault(r.doc_code, []).append(r)

    # 1. Ung Thien: identical copy inside nested ZIP auto-merged to 1 + Hanoi diacritic + sibling unit name!
    assert len(by_code["MT-T01X10369.00"]) == 1
    r_ut = by_code["MT-T01X10369.00"][0]
    assert r_ut.status == RawNormStatus.VALID
    assert r_ut.ward == "Xã Ứng Thiên"
    assert "Ứng Thiên" in r_ut.unit_name
    assert r_ut.identical_duplicate_count == 1
    assert r_ut.selected is True

    # 2. Non-Hanoi Unicode ward (Xã Tân Lập) works seamlessly without dictionary!
    assert len(by_code["CP-T27X00001.00"]) == 1
    r_bn = by_code["CP-T27X00001.00"][0]
    assert r_bn.status == RawNormStatus.VALID
    assert r_bn.ward == "Xã Tân Lập"

    # 3. Broken workbook flagged ERROR & NOT selected!
    assert len(by_code["MT-T01X99999.00"]) == 1
    assert by_code["MT-T01X99999.00"][0].status == RawNormStatus.ERROR
    assert by_code["MT-T01X99999.00"][0].selected is False

    # 4. Quảng Oai (2 DIFFERENT SHA-256) flagged DUPLICATE_CONFLICT with BOTH unselected!
    qo_recs = by_code["MT-T01X09619.00"]
    assert len(qo_recs) == 2
    assert all(r.status == RawNormStatus.DUPLICATE_CONFLICT and not r.selected for r in qo_recs)

    # Attempting to select BOTH conflicts MUST be blocked by validate_export_selection!
    qo_recs[0].selected = True
    qo_recs[1].selected = True
    _sel, errs = validate_export_selection(scan.records)
    assert any("MT-T01X09619.00" in e for e in errs)

    # Picking ONLY the newer v2 (extra_a1_rows=3) resolves conflict cleanly!
    v2_rec = max(qo_recs, key=lambda r: r.a1_rows)
    v1_rec = min(qo_recs, key=lambda r: r.a1_rows)
    v2_rec.selected = True
    v1_rec.selected = False
    sel_ok, errs_ok = validate_export_selection(scan.records)
    assert not errs_ok
    assert len(sel_ok) == 3

    # Export and verify BYTE-FOR-BYTE SHA-256 integrity + downstream excel_matcher compatibility!
    out_dir = tmp_path / "CHUAN_HOA_OUT"
    exp = export_normalized_bundle(
        records=scan.records,
        output_dir=out_dir,
        ignored_files=scan.ignored_files,
        target_new_password="=SpecialPwd@2026",
        template_mode="ACCOUNT_SETUP",
    )
    assert exp.exported_count == 3
    assert exp.sha256_verified is True

    exported_files = list(exp.excel_dir.glob("*.xlsx"))
    assert len(exported_files) == 3
    exported_shas = {hashlib.sha256(p.read_bytes()).hexdigest() for p in exported_files}
    assert hashlib.sha256(b_ungthien).hexdigest() in exported_shas
    assert hashlib.sha256(b_quangoai_v2).hexdigest() in exported_shas
    assert hashlib.sha256(b_bacninh).hexdigest() in exported_shas

    # Verify Account Excel formula-injection protection & reconciliation!
    store = AccountExcelStore(exp.account_excel_path, create_backup=False)
    _sh, rows = store.load_rows()
    assert len(rows) == 3
    assert all(r.target_new_password == "=SpecialPwd@2026" for r in rows)

    match_rep = reconcile_accounts_with_excels(exp.account_excel_path, exp.excel_dir, use_secretary=True)
    assert len(match_rep.missing_excel) == 0
    assert len(match_rep.duplicate_excel) == 0
    assert len(match_rep.missing_credentials) == 3  # All 3 files matched cleanly, awaiting Mode 1 creds!


# =====================================================================
# 2. excel_matcher 10-Sheet Filter on Auxiliary Files
# =====================================================================
def test_excel_matcher_filters_aux_xlsx_but_keeps_true_10sheet_duplicates(tmp_path: Path):
    acct = tmp_path / "accounts.xlsx"
    create_account_template_xlsx(acct, template_mode="DATA_ENTRY")
    wb = openpyxl.load_workbook(acct)
    ws = wb["Mau_Chuan"]
    ws.append([1, "Xã Bình Minh", "Ủy ban MTTQ xã Bình Minh", "MT-T01X10126.00", "", "kk_bm", "Pwd1!", "bt_bm", "Pwd1!"])
    ws.append([2, "Xã Ứng Thiên", "Ủy ban MTTQ xã Ứng Thiên", "MT-T01X10369.00", "", "kk_ut", "Pwd1!", "bt_ut", "Pwd1!"])
    wb.save(acct)
    wb.close()

    src_dir = tmp_path / "RAW_MIX"
    src_dir.mkdir()
    # Unit 1: 1 real 10-sheet + 1 auxiliary 1-sheet sharing same code -> MUST MATCH cleanly!
    create_valid_excel(src_dir / "3_TAI-LEN_MT-T01X10126.00.xlsx", unit_name="Ủy ban MTTQ xã Bình Minh")
    (src_dir / "2_Danh-sach-viec_MT-T01X10126.00.xlsx").write_bytes(_make_aux_xlsx_bytes("Phụ lục Bình Minh"))

    # Unit 2: TWO real 10-sheet files sharing same code -> MUST STILL flag DUPLICATE_EXCEL!
    create_valid_excel(src_dir / "A_MT-T01X10369.00.xlsx", unit_name="Ủy ban MTTQ xã Ứng Thiên")
    create_valid_excel(src_dir / "B_MT-T01X10369.00.xlsx", unit_name="Ủy ban MTTQ xã Ứng Thiên")

    rep = reconcile_accounts_with_excels(acct, src_dir, use_secretary=True)
    assert [m.doc_code for m in rep.matched] == ["MT-T01X10126.00"]
    assert [d.doc_code for d in rep.duplicate_excel] == ["MT-T01X10369.00"]


# =====================================================================
# 3. Mode 1 Selected-Row Rerun (Even SUCCESS Rows!) & Scope Isolation
# =====================================================================
def test_mode1_rerun_completed_selected_rows_scopes_and_skip_temp_pwd(tmp_path: Path):
    acct = tmp_path / "m1.xlsx"
    create_account_template_xlsx(acct, template_mode="ACCOUNT_SETUP")
    wb = openpyxl.load_workbook(acct)
    ws = wb["Mau_Chuan"]
    # Row 3: ALREADY SUCCESS on both!
    ws.cell(row=3, column=2, value="Xã Ứng Thiên")
    ws.cell(row=3, column=3, value="MTTQ xã Ứng Thiên")
    ws.cell(row=3, column=4, value="MT-T01X10369.00")
    ws.cell(row=3, column=6, value="kekhai_ut")
    ws.cell(row=3, column=7, value="OldKK@26")
    ws.cell(row=3, column=8, value="pheduyet_ut")
    ws.cell(row=3, column=9, value="OldBT@26")
    ws.cell(row=3, column=10, value="NewPwd@26")
    ws.cell(row=3, column=11, value="SUCCESS")
    ws.cell(row=3, column=12, value="OldKK@26")
    ws.cell(row=3, column=15, value="SUCCESS")
    ws.cell(row=3, column=16, value="OldBT@26")
    # Row 4: Pending row (MUST NOT be touched when only row 3 is selected!)
    ws.cell(row=4, column=2, value="Xã Bình Minh")
    ws.cell(row=4, column=3, value="MTTQ xã Bình Minh")
    ws.cell(row=4, column=4, value="MT-T01X10126.00")
    ws.cell(row=4, column=6, value="kekhai_bm")
    ws.cell(row=4, column=8, value="pheduyet_bm")
    ws.cell(row=4, column=10, value="NewPwd@26")
    wb.save(acct)
    wb.close()

    # Fake drivers tracking every call
    admin_calls = []
    web_calls = []
    desk_calls = []

    fake_admin = MagicMock()
    def _find_exact(u):
        admin_calls.append(u)
        row = WebUserRow(full_name=u, username=u, organization="Test", status_raw="Hoạt động", status=WebAccountStatus.ACTIVE)
        return row, [row]
    fake_admin.find_exact_user.side_effect = _find_exact
    fake_admin.reset_password_and_read_temp.side_effect = lambda _m, cb: cb("TempPwd#99")

    fake_web = MagicMock()
    def _web_proc(acc, **_kw):
        web_calls.append((acc.username, acc.current_password))
        return PasswordChangeResult(
            row_index=acc.row_index, row_indices=acc.row_indices, sheet_name=acc.sheet_name,
            username=acc.username, account_type="pheduyet", status=AccountProcessStatus.SUCCESS,
            applied_password="NewPwd@26",
        )
    fake_web.process_account.side_effect = _web_proc

    fake_desk = MagicMock()
    def _desk_proc(account, **_kw):
        desk_calls.append((account.username, account.current_password))
        return PasswordChangeResult(
            row_index=account.row_index, row_indices=account.row_indices, sheet_name=account.sheet_name,
            username=account.username, account_type="kekhai", status=AccountProcessStatus.SUCCESS,
            applied_password="NewPwd@26",
        )
    fake_desk.change_kekhai_password_flow.side_effect = _desk_proc

    eng = AccountWorkflowEngine(
        config=RunConfig(),
        logger=logging.getLogger("test_m1_rerun"),
        admin_driver=fake_admin,
        web_changer=fake_web,
        desktop_driver=fake_desk,
    )

    # A) Re-run ONLY row 3 (already SUCCESS!) with scope='PHEDUYET_ONLY'
    eng.run_account_setup(
        excel_path=str(acct),
        selected_row_indices=[3],
        force_rerun_completed=True,
        account_scope="PHEDUYET_ONLY",
        reset_before_run=True,
    )
    assert admin_calls == ["pheduyet_ut"]
    assert web_calls == [("pheduyet_ut", "TempPwd#99")]
    assert desk_calls == []  # kekhai untouched!

    store = AccountExcelStore(acct, create_backup=False)
    _sh, rows = store.load_rows()
    assert rows[0].effective_pheduyet_password == "NewPwd@26"
    assert rows[0].effective_kekhai_password == "OldKK@26"  # preserved!
    assert rows[1].bot_status == "" and rows[1].bt_bot_status == ""  # row 4 untouched!

    # B) Re-run ONLY row 3 with skip_temp_pwd=True & scope='KEKHAI_ONLY' -> ZERO Admin Chrome calls!
    admin_calls.clear()
    web_calls.clear()
    desk_calls.clear()
    eng.run_account_setup(
        excel_path=str(acct),
        selected_row_indices=[3],
        force_rerun_completed=True,
        account_scope="KEKHAI_ONLY",
        skip_temp_pwd=True,
        reset_before_run=True,
    )
    assert admin_calls == []
    assert web_calls == []
    assert desk_calls == [("kekhai_ut", "OldKK@26")]

    _sh, rows2 = store.load_rows()
    assert rows2[0].effective_kekhai_password == "NewPwd@26"

    # C) Excluded rows: excluding row 4 leaves 0 pending rows in full Mode 1 run!
    admin_calls.clear()
    eng.run_account_setup(excel_path=str(acct), excluded_row_indices=[4])
    assert admin_calls == []


# =====================================================================
# 4. Mode 2 '+ Thêm đơn vị thủ công' Helper
# =====================================================================
def test_manual_unit_helper_direct_autoscan_3tier_conflict_and_reverse_sync(tmp_path: Path):
    src_dir = tmp_path / "EXCEL_KE_KHAI"
    src_dir.mkdir()
    xlsx_ut = src_dir / "3_TAI-LEN_MT-T01X10369.00_MTTQ-xa-Ung-Thien.xlsx"
    create_valid_excel(xlsx_ut, unit_name="Ủy ban Mặt trận Tổ quốc Việt Nam xã Ứng Thiên")
    # Put an auxiliary non-10-sheet file with same code to confirm auto-scan ignores it!
    (src_dir / "2_Danh-sach_MT-T01X10369.00.xlsx").write_bytes(_make_aux_xlsx_bytes("Phụ lục Ứng Thiên"))

    # Linked Account Excel with 2 rows sharing the same commune secretary
    acct = tmp_path / "DS_TK.xlsx"
    create_account_template_xlsx(acct, template_mode="DATA_ENTRY")
    wb = openpyxl.load_workbook(acct)
    ws = wb["Mau_Chuan"]
    ws.append([1, "Xã Ứng Thiên", "MTTQ xã Ứng Thiên", "MT-T01X10369.00", "", "kk_ut_old", "OldKK", "bt_ut", "OldBT"])
    ws.append([2, "Xã Ứng Thiên", "Đảng ủy xã Ứng Thiên", "Đ-T01X10369.00", "", "kk_du", "OldDU", "bt_ut", "OldBT"])
    wb.save(acct)
    wb.close()

    assert extract_doc_code_from_excel_filename(str(xlsx_ut)) == "MT-T01X10369.00"

    # Case 1: Blank excel_file_path -> auto-scan finds exact 10-sheet file + reverse-syncs to Account Excel!
    du_lieu = tmp_path / "DU_LIEU_GHEP"
    unit, synced = create_or_update_manual_unit(
        unit_code="MT-T01X10369.00",
        secretary_user="bt_ut",
        secretary_pwd="NewBT@26",
        unit_user="kk_ut_new",
        unit_pwd="NewKK@26",
        target_root_dir=du_lieu,
        hierarchy_levels=2,
        excel_file_path="",
        auto_search_dirs=[src_dir],
        expected_period="Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026",
        sync_account_excel_path=str(acct),
    )
    assert unit.unit_code == "MT-T01X10369.00"
    assert unit.secretary_creds.password == "NewBT@26"
    assert unit.unit_creds.username == "kk_ut_new"
    assert synced == 2  # Both MTTQ row AND sibling Đảng ủy row sharing bt_ut got updated!

    store = AccountExcelStore(acct, create_backup=False)
    _sh, rows = store.load_rows()
    assert rows[0].kekhai_username == "kk_ut_new"
    assert rows[0].kekhai_password == "NewKK@26"
    assert rows[0].pheduyet_password == "NewBT@26"
    assert rows[1].pheduyet_password == "NewBT@26"  # sibling commune row synced too!

    # Case 2: 3-tier mode with direct pick & blank unit_code (auto-extracted from filename!)
    du_lieu_3 = tmp_path / "DU_LIEU_3CAP"
    u3, _ = create_or_update_manual_unit(
        unit_code="",
        secretary_user="bt_ut",
        secretary_pwd="NewBT@26",
        unit_user="kk_ut_new",
        unit_pwd="NewKK@26",
        target_root_dir=du_lieu_3,
        hierarchy_levels=3,
        upper_secretary_line="bt_tinh | Tinh@26",
        excel_file_path=str(xlsx_ut),
        expected_period="Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026",
    )
    assert u3.unit_code == "MT-T01X10369.00"
    assert u3.upper_secretary_creds is not None
    assert u3.upper_secretary_creds.username == "bt_tinh"

    # Case 3: Conflict guard when 2 DIFFERENT 10-sheet files share same doc_code
    alt_dir = tmp_path / "ALT_DIR"
    alt_dir.mkdir()
    alt_xlsx = alt_dir / "ALT_MT-T01X10369.00.xlsx"
    alt_xlsx.write_bytes(_make_10sheet_bytes(tmp_path, "alt_diff.xlsx", "Ủy ban Mặt trận Tổ quốc Việt Nam xã Ứng Thiên", extra_a1_rows=3))
    with pytest.raises(ValueError, match="KHÁC NỘI DUNG"):
        find_single_excel_for_doc_code("MT-T01X10369.00", [src_dir, alt_dir])

    # Case 4: Missing file raises clear FileNotFoundError
    with pytest.raises(FileNotFoundError):
        find_single_excel_for_doc_code("MT-T01X88888.00", [src_dir])


# =====================================================================
# 5. Sidebar GUI & All Dialogs Smoke-Test (Offscreen PySide6)
# =====================================================================
def test_v240_sidebar_gui_pages_and_dialogs_offscreen(tmp_path: Path):
    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    from PySide6.QtWidgets import QApplication
    from src.gui import MainWindow
    from src.gui_dialogs import ManualUnitDialog, Mode1RunSelectedDialog, SettingsDialog

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    win.show()
    app.processEvents()

    # Sidebar navigation buttons & backward-compatible attributes all exist!
    for attr in (
        "btn_nav_raw", "btn_nav_m1", "btn_nav_m2", "btn_nav_m3",
        "btn_settings", "btn_update", "btn_stop",
        "btn_m1_run_sel", "btn_m1_remove_sel",
        "btn_manual_add", "btn_toggle_log",
        "chk_pipeline_parallel", "ed_admin_user", "ed_admin_pass", "btn_toggle_admin_pass",
    ):
        assert hasattr(win, attr), f"Missing widget attribute {attr}"

    # Switch cleanly across all 4 pages + Folder/Excel sources + 2/3-tier + collapsible log!
    win._select_nav_page("RAW")
    assert win.main_stack.currentIndex() == 0
    win._set_mode(AppMode.ACCOUNT_SETUP)
    assert win.main_stack.currentIndex() == 1 and win.ctrl_stack.currentIndex() == 0
    win._set_mode(AppMode.DATA_ENTRY)
    assert win.ctrl_stack.currentIndex() == 1
    win._set_data_entry_source("EXCEL", emit_log=False)
    win._set_hierarchy_levels(3, emit_log=False)
    win._set_mode(AppMode.FULL_PIPELINE)
    assert win.ctrl_stack.currentIndex() == 2

    # Collapsible log toggle works cleanly
    win._on_toggle_log_panel()
    assert win._log_collapsed is True and win.log_box.isVisible() is False
    win._on_toggle_log_panel()
    assert win._log_collapsed is False and win.log_box.isVisible() is True

    # Instantiate all 3 dialogs cleanly
    dlg_set = SettingsDialog(win)
    assert dlg_set.tabs.count() == 2
    dlg_m1 = Mode1RunSelectedDialog(["Hàng 3: MT-T01X10369.00"], has_completed_rows=True, parent=win)
    assert dlg_m1.selected_choice() == ("SETUP", "BOTH", False)
    dlg_man = ManualUnitDialog(target_root_dir=str(tmp_path), hierarchy_levels=3, parent=win)
    assert dlg_man.ed_upper_sec is not None

    dlg_man.close()
    dlg_m1.close()
    dlg_set.close()
    win.close()
