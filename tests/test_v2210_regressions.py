"""Regression tests for v2.2.10:
1. Desktop Step 5 & Step 7 handle Vietnamese thousands-separator dots/commas ('Tất cả 1.356', 'Xóa 1.356 dòng').
2. Step 5 delete confirmation modal matches dotted 'Xóa 1.356 dòng' button cleanly.
3. _select_all_rows_in_grid brings occluded WebView2 window to front and detects newly painted 'Xóa N dòng'
   BEFORE sending a duplicate untick click.
"""
import logging
from unittest.mock import MagicMock

from src.desktop_driver import (
    DELETE_N_ROWS_BTN_REGEX,
    TOTAL_ROWS_BTN_REGEX,
    VTVLDesktopDriver,
    _parse_vn_int,
)
from src.models import RunConfig


def test_vn_thousands_separator_regex_and_badge_parsing():
    assert _parse_vn_int("1.356") == 1356
    assert _parse_vn_int("10,500") == 10500
    assert _parse_vn_int("1 234") == 1234
    assert _parse_vn_int("0") == 0

    for label, expected in (
        ("Tất cả 1.356", 1356),
        ("Tất cả 12", 12),
        ("Tất cả 0", 0),
        ("Tất cả 12,345", 12345),
    ):
        m = TOTAL_ROWS_BTN_REGEX.match(label)
        assert m is not None and _parse_vn_int(m.group(1)) == expected

    for label, expected in (
        ("Xóa 1.356 dòng", 1356),
        ("Xóa 12 dòng", 12),
        ("Xóa 10,000 dòng", 10000),
    ):
        m = DELETE_N_ROWS_BTN_REGEX.match(label)
        assert m is not None and _parse_vn_int(m.group(1)) == expected

    drv = VTVLDesktopDriver(RunConfig(), logging.getLogger("test_v2210_vn_int"))
    btn_total = MagicMock()
    btn_total.window_text.return_value = "Tất cả 1.356"
    btn_del = MagicMock()
    btn_del.window_text.return_value = "Xóa 1.356 dòng"
    btn_del.is_visible.return_value = True
    drv._query_type = MagicMock(return_value=[btn_total, btn_del])

    assert drv._read_total_rows_badge() == 1356
    found_btn, found_cnt = drv._find_delete_n_rows_button()
    assert found_btn is btn_del
    assert found_cnt == 1356


def test_select_all_rows_brings_occluded_window_to_front_before_second_click(monkeypatch):
    """When first click ticked the checkbox while Desktop App was hidden behind another window,
    bringing the window to front un-throttles WebView2 paint and detects 'Xóa 12 dòng' WITHOUT clicking again!
    """
    import src.desktop_driver as dd_mod

    monkeypatch.setattr(dd_mod.time, "sleep", lambda _s: None)
    drv = VTVLDesktopDriver(RunConfig(), logging.getLogger("test_v2210_occluded"))
    drv._wait_for_grid_loaded = MagicMock()
    drv._get_window_dpi_scale = MagicMock(return_value=1.0)

    fake_win = MagicMock()
    drv.ensure_app_connected = MagicMock(return_value=fake_win)

    fake_canvas = MagicMock()
    fake_canvas.rectangle.return_value = MagicMock(left=100, top=200)
    fake_dg = MagicMock()
    fake_dg.parent.return_value = fake_canvas
    drv._query_type = MagicMock(return_value=[fake_dg])

    state = {"front": False, "clicks": 0}
    del_btn = MagicMock()
    del_btn.window_text.return_value = "Xóa 12 dòng"

    def fake_bring_front(_w):
        state["front"] = True

    def fake_click(_w, _x, _y):
        state["clicks"] += 1

    def fake_find_del():
        if state["front"]:
            return del_btn, 12
        return None, 0

    drv._bring_to_front = fake_bring_front
    drv._click_physical_on_window = fake_click
    drv._find_delete_n_rows_button = fake_find_del

    # Force 4.0s poll loop to exit quickly in unit test
    t_vals = [0.0]

    def fake_monotonic():
        t_vals[0] += 5.0
        return t_vals[0]

    monkeypatch.setattr(dd_mod.time, "monotonic", fake_monotonic)

    btn, cnt = drv._select_all_rows_in_grid("C3", "STEP_5_DESKTOP_DELETE")
    assert btn is del_btn
    assert cnt == 12
    # Must NOT have sent a 2nd click after bringing window to front!
    assert state["clicks"] == 1
