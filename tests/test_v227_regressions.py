"""Regression tests for VTVL Auto Tool v2.2.7 fixes."""
import logging
from pathlib import Path
from unittest.mock import MagicMock

from openpyxl import Workbook, load_workbook

from src.account_excel_store import AccountExcelStore, create_account_template_xlsx
from src.constants import PackagingGroup
from src.desktop_driver import VTVLDesktopDriver
from src.excel_matcher import reconcile_accounts_with_excels, scan_declaration_excels
from src.models import Credentials, ExcelMetadata, RunConfig, UnitInput
from src.updater import build_windows_updater_script
from src.web_driver import VTVLWebDriver


def _make_dummy_unit() -> UnitInput:
    return UnitInput(
        folder_path="C:/dummy/DON_VI_031",
        folder_name="DON_VI_031",
        unit_code="QH-T01X09784.00",
        secretary_creds=Credentials("pheduyet_xa_mau", "Pass123!"),
        unit_creds=Credentials("kekhai_xa_mau_hdnd", "Pass456!"),
        excel_meta=ExcelMetadata(
            file_path="C:/dummy/DON_VI_031/HDND.xlsx",
            file_name="HDND.xlsx",
            sheet_names=[],
            unit_name="Hội đồng nhân dân xã Mẫu",
            period_text="01/10/2025 - 30/09/2026",
        ),
    )


def test_unapplied_target_new_password_never_used_as_live_credential(tmp_path: Path):
    """Col J (Mật khẩu mới) MUST NEVER masquerade as an active password when cols G/I are blank."""
    xlsx = create_account_template_xlsx(tmp_path / "cd1_3.xlsx", format_rows=10, template_mode="ACCOUNT_SETUP")
    wb = load_workbook(xlsx)
    ws = wb["Mau_Chuan"]
    ws.cell(3, 2, "Xã Mẫu")
    ws.cell(3, 3, "Trường TH Mẫu")
    ws.cell(3, 4, "CP-T01X00001.00.U001")
    ws.cell(3, 6, "kekhai_mau_th")
    ws.cell(3, 8, "pheduyet_mau")
    # Cols G (7) and I (9) intentionally empty; only Col J (10) filled
    ws.cell(3, 10, "DesiredNewPwd@2026")
    wb.save(xlsx)
    wb.close()

    store = AccountExcelStore(xlsx, create_backup=False)
    _, rows = store.load_rows()
    assert len(rows) == 1
    assert rows[0].effective_kekhai_password == ""
    assert rows[0].effective_pheduyet_password == ""

    src_dir = tmp_path / "excels"
    src_dir.mkdir()
    wb_d = Workbook()
    wb_d.save(src_dir / "CP-T01X00001.00.U001_Truong_TH.xlsx")
    wb_d.close()

    rep = reconcile_accounts_with_excels(xlsx, src_dir, use_secretary=True)
    assert len(rep.matched) == 0
    assert len(rep.missing_credentials) == 1


def test_shared_web_status_never_blocks_kekhai_temp_pwd_fetch(tmp_path: Path):
    """An ORG_CODE_NOT_FOUND or pheduyet-only error on Web_Status MUST NOT skip kekhai temp pwd retrieval."""
    xlsx = create_account_template_xlsx(tmp_path / "shared_status.xlsx", format_rows=10, template_mode="ACCOUNT_SETUP")
    wb = load_workbook(xlsx)
    ws = wb["Mau_Chuan"]
    # Row 3: pheduyet failed NOT_FOUND; kekhai untouched
    ws.cell(3, 2, "Xã A")
    ws.cell(3, 3, "Đơn vị 1")
    ws.cell(3, 4, "CP-T01X00001.00.U001")
    ws.cell(3, 6, "kekhai_xa_a_1")
    ws.cell(3, 8, "pheduyet_xa_a")
    ws.cell(3, 10, "NewPass@2026")
    ws.cell(3, 19, "NOT_FOUND")
    ws.cell(3, 20, "[pheduyet] Không tìm thấy 'pheduyet_xa_a' trên /nguoi-dung.")
    # Row 4: /to-chuc failed ORG_CODE_NOT_FOUND; both accounts untouched
    ws.cell(4, 2, "Xã B")
    ws.cell(4, 3, "Đơn vị 2")
    ws.cell(4, 6, "kekhai_xa_b_2")
    ws.cell(4, 8, "pheduyet_xa_b")
    ws.cell(4, 10, "NewPass@2026")
    ws.cell(4, 19, "ORG_CODE_NOT_FOUND")
    ws.cell(4, 20, "ORG_CODE_NOT_FOUND: Không thấy cơ quan")
    wb.save(xlsx)
    wb.close()

    store = AccountExcelStore(xlsx, create_backup=False)
    _, targets = store.fetch_temp_pwd_targets(use_secretary=True, retry_failed=False)
    usernames = {t.username for t in targets}
    assert "kekhai_xa_a_1" in usernames
    assert "pheduyet_xa_a" not in usernames
    assert "kekhai_xa_b_2" in usernames
    assert "pheduyet_xa_b" in usernames


def test_new_pastel_template_filenames_ignored_by_scanner(tmp_path: Path):
    src_dir = tmp_path / "src"
    src_dir.mkdir()
    create_account_template_xlsx(src_dir / "VTVL_Mau_DoiMK_ToanTrinh_CD1_3.xlsx", format_rows=10, template_mode="ACCOUNT_SETUP")
    create_account_template_xlsx(src_dir / "VTVL_Mau_NhapLieu_CD2.xlsx", format_rows=10, template_mode="DATA_ENTRY")
    wb = Workbook()
    wb.save(src_dir / "CP-T01X00001.00.U001_Unit.xlsx")
    wb.close()

    by_code, no_code = scan_declaration_excels(src_dir)
    assert "CP-T01X00001.00.U001" in by_code
    assert no_code == []


def test_updater_script_safe_for_paths_with_parentheses(tmp_path: Path):
    app_dir = tmp_path / "VTVL_Auto_Tool (1)"
    payload = tmp_path / "payload"
    app_dir.mkdir()
    payload.mkdir()

    bat = build_windows_updater_script(
        payload_root=payload,
        app_dir=app_dir,
        pid=9876,
        is_frozen=True,
        cleanup_dir=tmp_path / "stage" / "extracted",
    )
    assert "goto SKIP_INTERNAL" in bat
    assert ":SKIP_INTERNAL" in bat
    assert 'if exist "' not in bat  # No parenthesized `if exist "..." (...)` around app_dir!
    assert "DU_LIEU_GHEP" in bat
    assert "*.zip" in bat


def test_desktop_dismiss_file_dialog_never_launches_app_and_rejects_non_dialog_windows():
    drv = VTVLDesktopDriver(RunConfig(), logging.getLogger("test_v227"))
    drv._find_desktop_pids = MagicMock(return_value=[])
    drv.ensure_app_connected = MagicMock(side_effect=AssertionError("MUST NOT launch Desktop App!"))

    # Must return immediately without launching vtvl-desktop.exe
    drv._dismiss_stale_file_dialog_if_any()
    drv.ensure_app_connected.assert_not_called()

    # Fake Chrome window whose title contains "Mở" must be strictly rejected
    fake_chrome = MagicMock()
    fake_chrome.class_name.return_value = "Chrome_WidgetWin_1"
    fake_chrome.window_text.return_value = "Hướng dẫn mở rộng - Google Chrome"
    fake_chrome.process_id.return_value = 99999
    assert drv._is_file_open_dialog_window(fake_chrome, {1234}) is False

    # Fake #32770 owned by vtvl-desktop.exe MUST be accepted
    real_dlg = MagicMock()
    real_dlg.class_name.return_value = "#32770"
    real_dlg.window_text.return_value = "Open"
    real_dlg.process_id.return_value = 1234
    assert drv._is_file_open_dialog_window(real_dlg, {1234}) is True


def test_web_driver_step2_cancel_approval_then_return():
    """Verify Step 2 cancels 'Hủy phê duyệt' on row (e.g. Đan Phượng) then clicks 'Trả lại'."""
    drv = VTVLWebDriver(RunConfig(), logging.getLogger("test_v227"))
    unit = _make_dummy_unit()

    # Initial row has 'Hủy phê duyệt' button (no 'Trả lại')
    cancel_btn = MagicMock()
    cancel_btn.count.return_value = 1
    cancel_btn.is_visible.return_value = True
    cancel_btn.is_disabled.return_value = False
    cancel_btn.inner_text.return_value = "Hủy phê duyệt"

    empty_loc = MagicMock()
    empty_loc.count.return_value = 0

    initial_row = MagicMock()
    initial_row.locator.side_effect = lambda sel: MagicMock(first=cancel_btn if "Hủy phê duyệt" in sel else empty_loc)

    # After clicking 'Hủy phê duyệt', refreshed row exposes 'Trả lại' button
    ret_btn = MagicMock()
    ret_btn.count.return_value = 1
    ret_btn.is_visible.return_value = True
    ret_btn.is_disabled.return_value = False

    refreshed_row = MagicMock()
    refreshed_row.locator.side_effect = lambda sel: MagicMock(first=ret_btn if "Trả lại" in sel else empty_loc)

    drv._confirm_optional_dialog = MagicMock(return_value=True)
    drv._find_unit_tr_on_approval_queue = MagicMock(return_value=refreshed_row)
    drv._submit_return_dialog = MagicMock()

    ok = drv._try_cancel_and_return_on_approval_queue(
        unit=unit,
        row=initial_row,
        group=PackagingGroup.HDND_UBND,
        step="STEP_2_WEB_RETURN",
        tag="Bước 2",
    )
    assert ok is True
    cancel_btn.click.assert_called_once()
    ret_btn.click.assert_called_once()
    drv._submit_return_dialog.assert_called_once_with("STEP_2_WEB_RETURN")


def test_web_driver_step10_kpi_parse_and_checkbox_selection():
    """Verify KPI card parsing and Cách 2 ticking ALL approved child checkboxes in target group table."""
    drv = VTVLWebDriver(RunConfig(), logging.getLogger("test_v227"))

    fake_card = MagicMock()
    fake_card.inner_text.return_value = "Nhóm A · HĐND + UBND xã\nĐã tạo 11/17\nĐã duyệt 11\nChờ xử lý 0\nTỷ lệ 100%"
    app_v, cre_v, pend_v = drv._parse_group_card_kpi(fake_card)
    assert (app_v, cre_v, pend_v) == (11, 11, 0)

    # Build fake table: header checkbox + 2 approved rows + 1 'Chưa tạo' row
    hdr_cb = MagicMock()
    hdr_cb.count.return_value = 1
    hdr_cb.is_visible.return_value = True
    hdr_cb.is_disabled.return_value = False
    hdr_cb.is_checked.return_value = False

    def _make_row(txt: str, has_cb: bool):
        r = MagicMock()
        r.is_visible.return_value = True
        r.inner_text.return_value = txt
        cb = MagicMock()
        cb.count.return_value = 1 if has_cb else 0
        cb.is_visible.return_value = has_cb
        cb.is_disabled.return_value = False
        state = {"checked": False}
        cb.is_checked.side_effect = lambda: state["checked"]
        cb.check.side_effect = lambda **_kw: state.__setitem__("checked", True)
        r.locator.return_value = MagicMock(first=cb)
        return r, cb

    r1, cb1 = _make_row("UBND xã Mẫu CP-T01X09784.00 V321 Đã phê duyệt Xem hồ sơ Hủy phê duyệt", True)
    r2, cb2 = _make_row("HĐND xã Mẫu QH-T01X09784.00 V142 Đã phê duyệt Xem hồ sơ Hủy phê duyệt", True)
    r3, cb3 = _make_row("Phòng Kinh tế CP-T01X09784.00.M002 — Chưa tạo", False)

    rows_list = [r1, r2, r3]
    rows_loc = MagicMock()
    rows_loc.count.return_value = len(rows_list)
    rows_loc.nth.side_effect = lambda i: rows_list[i]

    fake_table = MagicMock()
    fake_table.locator.side_effect = lambda sel: MagicMock(first=hdr_cb) if "thead" in sel else rows_loc

    drv._find_group_card_and_table = MagicMock(return_value=(fake_card, fake_table))
    drv._expand_group_table_page_size = MagicMock()

    checked = drv._select_all_approved_checkboxes_in_group(PackagingGroup.HDND_UBND, step="STEP_10_WEB_PACKAGE")
    assert checked == 2
    hdr_cb.check.assert_called_once()
    cb1.check.assert_called_once()
    cb2.check.assert_called_once()
    cb3.check.assert_not_called()


def test_run_config_excel_staging_dir_isolated():
    cfg = RunConfig.from_dict({"data_root_dir": "C:/Custom/DU_LIEU", "excel_staging_dir": "C:/App/DU_LIEU_GHEP"})
    assert cfg.data_root_dir == "C:/Custom/DU_LIEU"
    assert cfg.excel_staging_dir == "C:/App/DU_LIEU_GHEP"
    assert RunConfig.from_dict(cfg.to_dict()).excel_staging_dir == "C:/App/DU_LIEU_GHEP"
