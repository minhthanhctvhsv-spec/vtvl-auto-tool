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


def test_admin_web_auto_launch_and_wait_login(monkeypatch):
    """Verify AdminWebDriver auto-launches Chrome Debug when closed and auto-resumes after admin login."""
    import src.admin_web_driver as awd

    status_calls = iter([(False, ""), (True, "Chrome/130")])
    launched_ports = []

    monkeypatch.setattr(awd, "check_cdp_status", lambda url, timeout=1.5: next(status_calls, (True, "Chrome/130")))
    monkeypatch.setattr(awd, "launch_chrome_debug", lambda cdp_port=9222, target_url="", profile_dir=None: launched_ports.append(cdp_port))

    fake_page = MagicMock()
    fake_page.url = "https://kekhaivtvl.dcs.vn/nguoi-dung"
    fake_ctx = MagicMock()
    fake_ctx.pages = [fake_page]
    fake_browser = MagicMock()
    fake_browser.contexts = [fake_ctx]
    fake_pw = MagicMock()
    fake_pw.chromium.connect_over_cdp.return_value = fake_browser

    drv = awd.AdminWebDriver(cdp_url="http://127.0.0.1:9222")
    drv._pw = fake_pw
    drv.connect(auto_launch=True)
    assert launched_ports == [9222]
    assert drv._page is fake_page

    # Wait-for-login: starts on login page, transitions to logged-in after 1 poll -> resumes cleanly!
    login_states = iter([True, True, False, False])
    drv._is_login_page = lambda: next(login_states, False)
    fake_page.is_closed.return_value = False
    monkeypatch.setattr(awd.time, "sleep", lambda _s: None)
    drv._wait_for_admin_login_if_needed(wait_login_sec=10)


def test_detect_auth_screen_dashboard_with_2_edits_never_misclassified_as_login():
    """CRITICAL regression test: Dashboard with 2 visible Edit controls MUST return DASHBOARD, NOT LOGIN!"""
    drv = VTVLDesktopDriver(RunConfig(), logging.getLogger("test_auth_screen"))
    drv.ensure_app_connected = MagicMock()
    drv._find_by_automation_id = MagicMock(return_value=None)  # No vtvl-cur/new/re or vtvl-u/p
    drv._visible_edits = MagicMock(return_value=[MagicMock(), MagicMock()])  # 2 dashboard search inputs!
    drv._find_by_type = MagicMock(
        side_effect=lambda ct, texts, exact=False, timeout_sec=0.1: (
            MagicMock() if texts == ["Tài khoản"] else None
        )
    )
    assert drv._detect_auth_screen() == DesktopAuthScreen.DASHBOARD


def test_web_driver_falls_back_to_system_chrome_when_playwright_chromium_missing(monkeypatch):
    """Even if old config.json has use_installed_chrome=False and ms-playwright Chromium is missing,
    VTVLWebDriver.start() MUST automatically fall back to Google Chrome / Edge instead of failing!
    """
    import src.web_driver as wd_mod

    launch_calls = []
    fake_page = MagicMock()
    fake_page.is_closed.return_value = False
    fake_ctx = MagicMock()
    fake_ctx.new_page.return_value = fake_page
    fake_browser = MagicMock()
    fake_browser.new_context.return_value = fake_ctx

    def fake_launch(**kwargs):
        launch_calls.append(kwargs)
        if "channel" not in kwargs and "executable_path" not in kwargs:
            raise RuntimeError("Executable doesn't exist at ms-playwright/chromium-1260/chrome.exe")
        if kwargs.get("channel") == "chrome":
            return fake_browser
        raise RuntimeError("unexpected")

    fake_pw = MagicMock()
    fake_pw.chromium.launch.side_effect = fake_launch
    fake_pw_cm = MagicMock()
    fake_pw_cm.start.return_value = fake_pw
    monkeypatch.setattr(wd_mod, "sync_playwright", lambda: fake_pw_cm)
    monkeypatch.setattr(wd_mod, "find_system_chrome_exe", lambda: None)

    cfg = RunConfig(use_installed_chrome=False, headless_web=False)
    drv = wd_mod.VTVLWebDriver(cfg, logging.getLogger("test_wd_fallback"))
    drv.start()

    assert len(launch_calls) == 2
    assert "channel" not in launch_calls[0]
    assert launch_calls[1].get("channel") == "chrome"
    assert drv._page is fake_page


def test_desktop_password_paste_requires_clear_to_zero_before_accepting_match(monkeypatch):
    """CRITICAL login safety test: stale masked dots of identical length MUST NEVER pass as filled!"""
    import src.desktop_driver as dd_mod

    monkeypatch.setattr(dd_mod.time, "sleep", lambda _s: None)
    drv = VTVLDesktopDriver(RunConfig(), logging.getLogger("test_pwd_clear"))
    drv.ensure_app_connected = MagicMock(return_value=MagicMock())
    drv._bring_to_front = MagicMock()
    drv._post_click_webview = MagicMock(return_value=True)
    drv._click_physical = MagicMock()
    drv._send_keys = MagicMock()

    # Case 1: Box is stuck with 15 stale masked dots and NEVER clears -> MUST return False!
    stuck_ctrl = MagicMock()
    stuck_ctrl.rectangle.return_value = MagicMock(left=0, top=0, right=100, bottom=30, width=lambda: 100, height=lambda: 30)
    drv._read_edit_value = MagicMock(return_value="•" * 15)
    drv._post_type_text_webview = MagicMock(return_value=True)
    assert drv._paste_into_edit(stuck_ctrl, "MatKhauMau@2026", is_password=True) is False

    # Case 2: Box clears to 0 first, then receives all 15 chars -> MUST return True!
    state = {"val": "•" * 15}
    drv._read_edit_value = MagicMock(side_effect=lambda _c: state["val"])

    def fake_type(_win, text, cur_len=0):
        state["val"] = "" if text == "" else ("•" * len(text))
        return True

    drv._post_type_text_webview = MagicMock(side_effect=fake_type)
    assert drv._paste_into_edit(stuck_ctrl, "MatKhauMau@2026", is_password=True) is True


def test_web_login_refuses_click_when_credentials_not_verified(monkeypatch):
    """CRITICAL login safety test: BOTH VTVLWebDriver and WebSecretaryPasswordChanger MUST refuse
    to click Login if input_value() does not match 100% or fails to read!
    """
    import src.web_driver as wd_mod
    from src.account_models import KeycloakScreen
    from src.models import AutomationError, Credentials

    monkeypatch.setattr(wd_mod.time, "sleep", lambda _s: None)
    drv = wd_mod.VTVLWebDriver(RunConfig(), logging.getLogger("test_web_login_guard"))
    drv.start = MagicMock()
    drv._wait_network_idle = MagicMock()
    drv._is_on_login_page = MagicMock(return_value=True)
    fake_page = MagicMock()
    fake_page.url = "https://kekhaivtvl.dcs.vn/auth/realms/vtvl/protocol/openid-connect/auth"
    drv._page = fake_page

    user_in = MagicMock()
    user_in.input_value.return_value = "pheduyet_xamau"
    pwd_in = MagicMock()
    pwd_in.input_value.return_value = ""  # Password failed to stick!
    submit_btn = MagicMock()
    submit_btn.is_disabled.return_value = False

    def fake_find(cands, timeout_ms=5000):
        joined = " ".join(cands).lower()
        if "username" in joined:
            return user_in
        if "password" in joined:
            return pwd_in
        return submit_btn

    drv._find_first_visible = MagicMock(side_effect=fake_find)

    with pytest.raises(AutomationError, match="hủy bấm Đăng nhập"):
        drv.ensure_logged_in(Credentials("pheduyet_xamau", "MatKhauMau@2026#"))
    submit_btn.click.assert_not_called()

    # Also verify WebSecretaryPasswordChanger refuses click when password input is short
    changer = WebSecretaryPasswordChanger(logger=logging.getLogger("test_wpc_guard"))
    changer._detect_screen = MagicMock(return_value=KeycloakScreen.LOGIN)
    u_loc = MagicMock()
    u_loc.input_value.return_value = "pheduyet_xamau"
    p_loc = MagicMock()
    p_loc.input_value.return_value = "partial"
    s_loc = MagicMock()
    changer._first_visible = MagicMock(side_effect=[u_loc, p_loc, s_loc])
    sc, err = changer._fill_and_submit_login(MagicMock(), "pheduyet_xamau", "MatKhauMau@2026#")
    assert sc == KeycloakScreen.LOGIN
    assert "hủy bấm Đăng nhập" in err
    s_loc.click.assert_not_called()


def test_mandatory_maximize_for_web_chrome_and_desktop_app(monkeypatch):
    """Verify both Web Chrome (CDP + --start-maximized + no_viewport) and Desktop App (SW_MAXIMIZE)
    are forced to full maximized screen whenever the tool launches or focuses them."""
    import logging
    from unittest.mock import MagicMock
    from src.admin_web_driver import maximize_playwright_page
    from src.desktop_driver import VTVLDesktopDriver, win32con, win32gui
    from src.models import RunConfig
    from src.web_password_changer import WebSecretaryPasswordChanger

    # 1. CDP maximize_playwright_page transitions normal -> maximized and brings to front
    sent_cmds = []

    class FakeCDP:
        def send(self, method, params=None):
            sent_cmds.append((method, params))
            if method == "Browser.getWindowForTarget":
                return {"windowId": 77, "bounds": {"windowState": "normal"}}
            return {}

        def detach(self):
            sent_cmds.append(("detach", None))

    fake_page = MagicMock()
    fake_page.context.new_cdp_session.return_value = FakeCDP()
    assert maximize_playwright_page(fake_page) is True
    assert ("Browser.getWindowForTarget", None) in sent_cmds
    assert ("Browser.setWindowBounds", {"windowId": 77, "bounds": {"windowState": "maximized"}}) in sent_cmds
    assert ("detach", None) in sent_cmds
    fake_page.bring_to_front.assert_called_once()

    # 2. WebSecretaryPasswordChanger launches Chrome with --start-maximized & no_viewport=True
    launch_calls = []
    ctx_calls = []

    class FakeCtx:
        def new_page(self):
            return fake_page

        def close(self):
            pass

    class FakeBrowser:
        def new_context(self, **kw):
            ctx_calls.append(kw)
            return FakeCtx()

        def close(self):
            pass

    class FakeChromium:
        def launch(self, **kw):
            launch_calls.append(kw)
            return FakeBrowser()

    class FakePW:
        chromium = FakeChromium()

        def stop(self):
            pass

    import playwright.sync_api as pw_sync

    monkeypatch.setattr(pw_sync, "sync_playwright", lambda: MagicMock(start=lambda: FakePW()))
    changer = WebSecretaryPasswordChanger(headless=False, logger=logging.getLogger("test_max_wpc"))
    changer.start()
    assert launch_calls and "--start-maximized" in launch_calls[0].get("args", [])

    # 3. VTVLDesktopDriver._maximize_window enforces SW_MAXIMIZE when window is not zoomed
    shown_calls = []
    monkeypatch.setattr(win32gui, "IsWindow", lambda h: True)
    monkeypatch.setattr(win32gui, "IsIconic", lambda h: False)
    monkeypatch.setattr(VTVLDesktopDriver, "_is_window_maximized", staticmethod(lambda h: False))
    monkeypatch.setattr(win32gui, "ShowWindow", lambda h, cmd: shown_calls.append((h, cmd)))

    desk = VTVLDesktopDriver(RunConfig(), logging.getLogger("test_max_desk"))
    fake_win = MagicMock()
    fake_win.handle = 9999
    desk._maximize_window(fake_win)
    assert (9999, win32con.SW_MAXIMIZE) in shown_calls





