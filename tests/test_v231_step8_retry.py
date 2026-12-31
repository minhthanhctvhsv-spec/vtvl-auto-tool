"""Regression tests for v2.3.1:
1. Step 8 auto-reclicks 'Giao nộp hồ sơ kê khai' (up to 3x) when 1st click returns to idle/enabled
   with 'Máy chủ chưa nạp được...' and 2nd click succeeds with a new receipt!
2. Step 8 NEVER re-clicks while 'Hồ sơ nhiều dòng có thể mất vài chục phút... không bấm lại' is
   active (button disabled/spinning), and recognizes 'vừa được chuyển sang Đã gửi cấp trên' toast.
3. Step 8 fails cleanly after 3 exhausted attempts instead of stalling for 240s.
"""
import logging
from unittest.mock import MagicMock

import pytest

from src.desktop_driver import VTVLDesktopDriver
from src.models import AutomationError, Credentials, ExcelMetadata, RunConfig, UnitInput


def _dummy_unit() -> UnitInput:
    return UnitInput(
        folder_name="DON_VI_TEST",
        folder_path="C:/dummy",
        unit_code="MT-T01X00008.00",
        secretary_creds=Credentials("pheduyet_test", "Pwd123"),
        unit_creds=Credentials("kekhai_test", "Pwd123"),
        excel_meta=ExcelMetadata(
            file_path="C:/dummy/HoSo.xlsx",
            file_name="HoSo.xlsx",
            unit_name="Ủy ban Mặt trận Tổ quốc Việt Nam phường Ngọc Hà",
            period_text="01/10/2025 – 30/09/2026",
            sheet_names=[],
        ),
    )


def test_step8_auto_reclicks_on_transient_idle_glitch_and_succeeds_on_second_click(monkeypatch):
    import src.desktop_driver as dd_mod

    now = [100.0]

    def fake_monotonic():
        return now[0]

    def fake_sleep(sec):
        now[0] += float(sec)

    monkeypatch.setattr(dd_mod.time, "monotonic", fake_monotonic)
    monkeypatch.setattr(dd_mod.time, "sleep", fake_sleep)

    drv = VTVLDesktopDriver(RunConfig(sync_timeout_sec=120), logging.getLogger("test_v231_reclick"))
    drv.verify_logged_in_unit_context = MagicMock()
    drv._navigate_sidebar = MagicMock()
    drv._wait_idle = MagicMock()
    drv._scroll_into_view = MagicMock()
    drv._find_modal_button = MagicMock(return_value=None)

    clicks = [0]
    submit_btn = MagicMock()
    submit_btn.is_enabled.return_value = True

    def fake_click(_ctrl):
        clicks[0] += 1

    drv._click = fake_click
    drv._find_by_type = MagicMock(return_value=submit_btn)

    def fake_texts():
        if clicks[0] == 0:
            return "Giao nộp hồ sơ kê khai GN-2025-02-MT-T01X00008.00-V324"
        if clicks[0] == 1:
            # Simulates exact live Ngoc Ha screen after 1st click glitch: button stays enabled + error note
            return (
                "Giao nộp hồ sơ kê khai "
                "Máy chủ chưa nạp được 68 dòng của hồ sơ giao nộp. Đồng chí xem danh sách, sửa trên máy rồi giao nộp lại. "
                "GN-2025-02-MT-T01X00008.00-V324"
            )
        # 2nd click succeeds with NEW receipt V495!
        return "Giao nộp thành công GN-2025-02-MT-T01X00008.00-V495"

    drv._collect_texts = fake_texts

    res = drv.step8_submit_profile(_dummy_unit())
    assert clicks[0] == 2
    assert res["receipt_number"] == "GN-2025-02-MT-T01X00008.00-V495"
    assert res["profile_version"] == "V495"


def test_step8_never_reclicks_while_spinning_and_accepts_da_gui_cap_tren_toast(monkeypatch):
    import src.desktop_driver as dd_mod

    now = [100.0]
    monkeypatch.setattr(dd_mod.time, "monotonic", lambda: now[0])
    monkeypatch.setattr(dd_mod.time, "sleep", lambda s: now.__setitem__(0, now[0] + float(s)))

    drv = VTVLDesktopDriver(RunConfig(sync_timeout_sec=120), logging.getLogger("test_v231_spin"))
    drv.verify_logged_in_unit_context = MagicMock()
    drv._navigate_sidebar = MagicMock()
    drv._wait_idle = MagicMock()
    drv._scroll_into_view = MagicMock()
    drv._find_modal_button = MagicMock(return_value=None)

    clicks = [0]
    submit_btn = MagicMock()
    submit_btn.is_enabled.side_effect = lambda: clicks[0] == 0  # Disabled (spinning) after click 1!
    drv._click = lambda _c: clicks.__setitem__(0, clicks[0] + 1)
    drv._find_by_type = MagicMock(return_value=submit_btn)

    polls = [0]

    def fake_texts():
        if clicks[0] == 0:
            return "Giao nộp hồ sơ kê khai GN-2025-02-MT-T01X00008.00-V324"
        polls[0] += 1
        if polls[0] <= 12:
            # Simulates long spinning submission (>10s): MUST NEVER re-click!
            return (
                "Hồ sơ nhiều dòng có thể mất vài chục phút. Đồng chí giữ phần mềm mở, không bấm lại. "
                "GN-2025-02-MT-T01X00008.00-V324"
            )
        if polls[0] == 13:
            return "Hồ sơ vừa được chuyển sang Đã gửi cấp trên lúc 14:43. GN-2025-02-MT-T01X00008.00-V324"
        return "Hồ sơ vừa được chuyển sang Đã gửi cấp trên lúc 14:43. GN-2025-02-MT-T01X00008.00-V496"

    drv._collect_texts = fake_texts

    res = drv.step8_submit_profile(_dummy_unit())
    assert clicks[0] == 1
    assert res["receipt_number"] == "GN-2025-02-MT-T01X00008.00-V496"
    assert res["profile_version"] == "V496"


def test_step8_fails_cleanly_after_3_exhausted_clicks(monkeypatch):
    import src.desktop_driver as dd_mod

    now = [100.0]
    monkeypatch.setattr(dd_mod.time, "monotonic", lambda: now[0])
    monkeypatch.setattr(dd_mod.time, "sleep", lambda s: now.__setitem__(0, now[0] + float(s)))

    drv = VTVLDesktopDriver(RunConfig(sync_timeout_sec=240), logging.getLogger("test_v231_fail3"))
    drv.verify_logged_in_unit_context = MagicMock()
    drv._navigate_sidebar = MagicMock()
    drv._wait_idle = MagicMock()
    drv._scroll_into_view = MagicMock()
    drv._find_modal_button = MagicMock(return_value=None)

    clicks = [0]
    submit_btn = MagicMock()
    submit_btn.is_enabled.return_value = True
    drv._click = lambda _c: clicks.__setitem__(0, clicks[0] + 1)
    drv._find_by_type = MagicMock(return_value=submit_btn)
    drv._collect_texts = MagicMock(
        return_value="Máy chủ chưa nạp được 68 dòng của hồ sơ giao nộp. GN-2025-02-MT-T01X00008.00-V324"
    )

    with pytest.raises(AutomationError, match="3/3 lần"):
        drv.step8_submit_profile(_dummy_unit())
    assert clicks[0] == 3
