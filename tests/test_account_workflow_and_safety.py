"""Tests for PasswordStrategy, secret masking, VN tone bug fix, Web/App channel guards, and AccountWorkflowEngine."""
import logging
from pathlib import Path
from unittest.mock import MagicMock

import pytest
from openpyxl import load_workbook

from src.account_excel_store import AccountExcelStore, create_account_template_xlsx
from src.account_models import (
    AccountProcessStatus,
    DesktopAuthScreen,
    PasswordChangeAccount,
    PasswordChangeResult,
    WebAccountStatus,
    WebUserRow,
)
from src.account_workflow import AccountWorkflowEngine
from src.desktop_driver import VTVLDesktopDriver
from src.logger_setup import SecretMaskingFilter, setup_logger
from src.models import RunConfig
from src.password_strategy import PasswordStrategy, is_non_credential_login_error
from src.validator import normalize_vn_tone_and_abbrevs
from src.web_password_changer import WebSecretaryPasswordChanger


def test_closed_syllable_vietnamese_tone_fix():
    assert normalize_vn_tone_and_abbrevs("Xã Hoà Phú") == "xã hòa phú"
    assert normalize_vn_tone_and_abbrevs("Toà án") == "tòa án"
    assert normalize_vn_tone_and_abbrevs("Phường Hoàng Mai") == "phường hoàng mai"
    assert normalize_vn_tone_and_abbrevs("Xã Quảng Bị") == "xã quảng bị"


def test_password_strategy_and_lockout_guards():
    s = PasswordStrategy()
    assert s.generate_candidates("TestPwd@2026#") == [
        "TestPwd@2026#",
        "TestPwd@2026#!",
        "TestPwd@2026#&",
        "TestPwd@2026#$",
        "TestPwd@2026##",
    ]
    assert s.should_retry_next_suffix("Mật khẩu mới không được trùng 5 mật khẩu gần nhất.") is True
    assert s.should_retry_next_suffix("Mật khẩu hiện tại không đúng") is False
    assert s.should_retry_next_suffix("Tài khoản đã bị tạm khóa 15 phút") is False
    assert s.should_retry_next_suffix("Timeout chờ phản hồi") is False

    assert is_non_credential_login_error("Tài khoản đang tạm khóa 15 phút") is True
    assert is_non_credential_login_error("Account is disabled") is True
    assert is_non_credential_login_error("Sai tên đăng nhập hoặc mật khẩu") is False


def test_secret_masking_in_logs(tmp_path: Path):
    masker = SecretMaskingFilter()
    masker.register_secret("SecretPwd!999")
    captured = []
    log_file = tmp_path / "test.log"
    logger = setup_logger(log_file, gui_callback=lambda lvl, msg: captured.append(msg), secret_masker=masker)
    logger.info("Đăng nhập thất bại với mật khẩu SecretPwd!999 cho user_a")

    assert captured and "SecretPwd!999" not in captured[0]
    assert "***REDACTED***" in captured[0]
    file_txt = log_file.read_text(encoding="utf-8")
    assert "SecretPwd!999" not in file_txt


def test_web_changer_rejects_kekhai():
    changer = WebSecretaryPasswordChanger()
    acc = PasswordChangeAccount(
        row_index=3,
        row_indices=[3],
        sheet_name="Mau_Chuan",
        username="kekhai_xamau_test",
        account_type="kekhai",
        current_password="Tmp123!",
        target_new_password="New123!",
    )
    with pytest.raises(ValueError, match="Bí thư"):
        changer.process_account(acc, PasswordStrategy())


def test_desktop_kekhai_password_change_auto_logs_out(tmp_path: Path):
    """Verify VTVLDesktopDriver changes kekhai pwd with suffix '!' retry AND immediately logs out on Dashboard."""
    cfg = RunConfig()
    logger = logging.getLogger("test_desk_pwd")
    drv = VTVLDesktopDriver(cfg, logger)

    drv._submit_desktop_login_once = MagicMock(return_value=(DesktopAuthScreen.FORCE_CHANGE_PASSWORD, ""))
    drv._submit_desktop_new_password_once = MagicMock(
        side_effect=[
            (False, DesktopAuthScreen.FORCE_CHANGE_PASSWORD, "Mật khẩu mới không được trùng 5 mật khẩu gần nhất."),
            (True, DesktopAuthScreen.DASHBOARD, ""),
        ]
    )
    drv._safe_logout_after_auth = MagicMock()
    drv._restart_app_to_login = MagicMock()

    acc = PasswordChangeAccount(
        row_index=3,
        row_indices=[3],
        sheet_name="Mau_Chuan",
        username="kekhai_xamau_ttdvth",
        account_type="kekhai",
        current_password="TmpPassword@1",
        target_new_password="MatKhauMau@2026#",
    )
    res = drv.change_kekhai_password_flow(acc, PasswordStrategy())
    assert res.status == AccountProcessStatus.SUCCESS
    assert res.applied_password == "MatKhauMau@2026#!"
    assert res.attempts == 2
    drv._safe_logout_after_auth.assert_called_once_with("kekhai_xamau_ttdvth")
    drv._restart_app_to_login.assert_not_called()


def test_account_workflow_end_to_end_and_smart_cdp_skip(tmp_path: Path):
    xlsx = create_account_template_xlsx(tmp_path / "accounts.xlsx", format_rows=10)
    wb = load_workbook(xlsx)
    ws = wb["Mau_Chuan"]
    ws.cell(row=3, column=2, value="Xã Mẫu A")
    ws.cell(row=3, column=3, value="Đơn vị 1")
    ws.cell(row=3, column=4, value="CP-T01X00001.00.U001")
    ws.cell(row=3, column=6, value="kekhai_xamau_u1")
    ws.cell(row=3, column=8, value="pheduyet_xamau")
    ws.cell(row=3, column=10, value="MatKhauMau@2026#")

    ws.cell(row=4, column=2, value="Xã Mẫu A")
    ws.cell(row=4, column=3, value="Đơn vị 2")
    ws.cell(row=4, column=4, value="CP-T01X00001.00.U002")
    ws.cell(row=4, column=6, value="kekhai_xamau_u2")
    ws.cell(row=4, column=8, value="pheduyet_xamau")
    ws.cell(row=4, column=10, value="MatKhauMau@2026#")
    wb.save(xlsx)
    wb.close()

    admin_mock = MagicMock()
    admin_mock.find_exact_user.side_effect = lambda u: (
        WebUserRow(full_name=u, username=u, organization="Xã Mẫu A", status_raw="Hoạt động", status=WebAccountStatus.ACTIVE),
        [WebUserRow(full_name=u, username=u, organization="Xã Mẫu A", status_raw="Hoạt động", status=WebAccountStatus.ACTIVE)],
    )

    def _fake_reset(user, cb):
        pwd = f"Tmp_{user.username}"
        cb(pwd)
        return pwd

    admin_mock.reset_password_and_read_temp.side_effect = _fake_reset

    web_changer_mock = MagicMock()
    web_changer_mock.process_account.side_effect = lambda acc, strategy, dry_run=False: PasswordChangeResult(
        row_index=acc.row_index,
        row_indices=acc.row_indices,
        sheet_name=acc.sheet_name,
        username=acc.username,
        account_type="pheduyet",
        status=AccountProcessStatus.SUCCESS,
        applied_password="MatKhauMau@2026#!",
        error_note="OK",
    )

    desk_mock = MagicMock()
    desk_mock.change_kekhai_password_flow.side_effect = lambda account, strategy, masker=None, dry_run=False: PasswordChangeResult(
        row_index=account.row_index,
        row_indices=account.row_indices,
        sheet_name=account.sheet_name,
        username=account.username,
        account_type="kekhai",
        status=AccountProcessStatus.SUCCESS,
        applied_password="MatKhauMau@2026#&" if account.row_index == 4 else "MatKhauMau@2026#",
        error_note="OK",
    )

    engine = AccountWorkflowEngine(
        config=RunConfig(),
        logger=logging.getLogger("test_acc_wf"),
        admin_driver=admin_mock,
        web_changer=web_changer_mock,
        desktop_driver=desk_mock,
    )

    summary = engine.run_account_setup(str(xlsx), use_secretary=True)
    assert not summary.stopped_early
    assert admin_mock.reset_password_and_read_temp.call_count == 3
    assert web_changer_mock.process_account.call_count == 1
    assert desk_mock.change_kekhai_password_flow.call_count == 2

    _, rows = AccountExcelStore(xlsx, create_backup=False).load_rows()
    assert rows[0].pheduyet_password == "MatKhauMau@2026#!"
    assert rows[1].pheduyet_password == "MatKhauMau@2026#!"
    assert rows[0].kekhai_password == "MatKhauMau@2026#"
    assert rows[1].kekhai_password == "MatKhauMau@2026#&"

    admin_mock.reset_mock()
    web_changer_mock.reset_mock()
    desk_mock.reset_mock()
    summary2 = engine.run_account_setup(str(xlsx), use_secretary=True)
    assert not summary2.stopped_early
    admin_mock.connect.assert_not_called()
    web_changer_mock.process_account.assert_not_called()
    desk_mock.change_kekhai_password_flow.assert_not_called()
