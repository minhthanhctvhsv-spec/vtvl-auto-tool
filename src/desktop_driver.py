"""Fast, live-verified Windows UI Automation (pywinauto UIA) driver for `vtvl-desktop.exe` v1.2.39.

Live-verified against Kê khai VTVL v1.2.39 (Tauri Window -> Document):
- Uses targeted `doc.descendants(control_type=...)` queries (0.01–0.05s instead of full-tree walks).
- Uses clipboard paste (`Ctrl+V`) for React-compatible text entry with any password symbols (`@`, `#`, `+`, `^`, `%`).
- Never closes `vtvl-desktop.exe` between units (switches accounts via `Tài khoản -> Đăng xuất`).
- Reads exact row counts from `Tất cả <N>` pill button + header/row checkboxes in `Nhập 09 biểu`.
- Uses exact live labels:
  - `Đồng bộ dữ liệu`: button `Cập nhật từ máy chủ`
  - `Nhập 09 biểu`: tabs `A1`, `C1`, `A2`, `B1`, `B2 chi tiết`, `B2 tổng hợp`, `C2`, `C3`, `D1`, `Dự báo`, `D2`; button `Xóa dòng`
  - `Nhập từ Excel`: dropzone button containing `bấm để chọn tệp`, validate button `Tải lên và kiểm tra`, commit button `Kết chuyển`
  - `Kiểm tra và gửi`: `Không còn lỗi phải sửa`, `Đủ các biểu bắt buộc có số liệu`
  - `Giao nộp hồ sơ`: button `Giao nộp hồ sơ kê khai`, tracks NEW receipt `GN-...` strictly different from previous receipt!
"""
from __future__ import annotations

import ctypes
import logging
import os
import re
import subprocess
import sys
import time
from pathlib import Path
from typing import TYPE_CHECKING, Any, Dict, List, Optional, Tuple

import psutil
import win32api
import win32clipboard
import win32con
import win32gui
from PIL import ImageGrab

if TYPE_CHECKING:
    from pywinauto import Desktop
    from pywinauto.controls.uiawrapper import UIAWrapper

from .account_excel_store import now_vn_timestamp
from .account_models import (
    AccountProcessStatus,
    DesktopAuthScreen,
    PasswordChangeAccount,
    PasswordChangeResult,
)
from .constants import DELETE_FORM_ORDER, WorkflowStep
from .logger_setup import SecretMaskingFilter, get_secret_masker
from .models import (
    AutomationError,
    NetworkError,
    RunConfig,
    SessionExpiredError,
    UnitInput,
)
from .password_strategy import PasswordStrategy, is_non_credential_login_error
from .validator import contains_exact_unit_code, normalize_text, periods_match, unit_names_match

GN_RECEIPT_REGEX = re.compile(r"\bGN-\d{4}-[A-Z0-9._-]+\b", re.IGNORECASE)
RECEIPT_REGEX = re.compile(
    r"(?:mã tra cứu|số biên nhận|mã biên nhận|mã gói|biên nhận)\s*[:：#]?\s*([A-Z0-9._-]+)",
    re.IGNORECASE,
)
VERSION_REGEX = re.compile(r"\bV\d+\b", re.IGNORECASE)
TOTAL_ROWS_BTN_REGEX = re.compile(r"^tất cả\s+(\d[\d.,\s\u00a0]*)$", re.IGNORECASE)
DELETE_N_ROWS_BTN_REGEX = re.compile(r"^xóa\s+(\d[\d.,\s\u00a0]*)\s+dòng$", re.IGNORECASE)


def _parse_vn_int(raw: str) -> int:
    """Parse Vietnamese/locale formatted integer strings such as '1.356', '1,356', or '12'."""
    digits = re.sub(r"[^\d]", "", str(raw or ""))
    return int(digits) if digits else 0


class _MOUSEINPUT(ctypes.Structure):
    _fields_ = [
        ("dx", ctypes.c_long),
        ("dy", ctypes.c_long),
        ("mouseData", ctypes.c_ulong),
        ("dwFlags", ctypes.c_ulong),
        ("time", ctypes.c_ulong),
        ("dwExtraInfo", ctypes.c_void_p),
    ]


class _INPUT(ctypes.Structure):
    _fields_ = [("type", ctypes.c_ulong), ("mi", _MOUSEINPUT)]


def _clipboard_clear() -> None:
    for _ in range(5):
        try:
            win32clipboard.OpenClipboard()
            try:
                win32clipboard.EmptyClipboard()
                return
            finally:
                win32clipboard.CloseClipboard()
        except Exception:
            time.sleep(0.05)


def _clipboard_set_text(text: str) -> None:
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()


class VTVLDesktopDriver:
    """Automates the Kê khai VTVL Desktop App (Steps 3–8) via fast targeted Windows UIA."""

    def __init__(self, config: RunConfig, logger: logging.Logger):
        self.config = config
        self.logger = logger
        self._desktop: Optional[Any] = None
        self._keyboard: Optional[Any] = None
        self._win: Optional[Any] = None
        self._current_user: Optional[str] = None
        self._current_password: Optional[str] = None
        self._just_synced_unit: Optional[str] = None

    def _init_uia(self) -> Tuple[Any, Any]:
        """Lazy-init UIA in MTA mode ONLY inside worker threads (never on Qt STA main thread).
        Also ensures Per-Monitor-V2 DPI awareness so physical mouse coords are always 1:1 on 4K displays.
        """
        try:
            ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
        except Exception:
            pass
        sys.coinit_flags = 0  # MUST be set before importing comtypes/pywinauto
        import tempfile
        import comtypes
        import comtypes.client

        # Ensure comtypes typelib cache is writable even inside a frozen PyInstaller .exe
        if getattr(sys, "frozen", False):
            gen_dir = Path(tempfile.gettempdir()) / "vtvl_auto_comtypes_gen"
            gen_dir.mkdir(parents=True, exist_ok=True)
            comtypes.client.gen_dir = str(gen_dir)
        try:
            comtypes.CoInitializeEx(comtypes.COINIT_MULTITHREADED)
        except OSError:
            pass
        from pywinauto import Desktop, keyboard

        if self._desktop is None:
            self._desktop = Desktop(backend="uia")
        if self._keyboard is None:
            self._keyboard = keyboard
        return self._desktop, self._keyboard

    def _legacy_do_default_action(self, ctrl: Any) -> bool:
        """Invoke WebView2 element via IUIAutomationLegacyIAccessiblePattern.DoDefaultAction() (zero mouse!)."""
        try:
            from pywinauto.uia_defines import IUIA

            uia_mod = IUIA().ui_automation_client
            pat = ctrl.element_info.element.GetCurrentPattern(10018)  # UIA_LegacyIAccessiblePatternId
            leg = pat.QueryInterface(uia_mod.IUIAutomationLegacyIAccessiblePattern)
            leg.DoDefaultAction()
            return True
        except Exception:
            return False

    def _get_desktop(self) -> Any:
        desk, _ = self._init_uia()
        return desk

    def _send_keys(self, keys: str) -> None:
        _, kb = self._init_uia()
        kb.send_keys(keys)

    @staticmethod
    def _is_window_maximized(hwnd: int) -> bool:
        try:
            return bool(ctypes.windll.user32.IsZoomed(int(hwnd)))
        except Exception:
            return False

    def _maximize_window(self, win: Any) -> None:
        """Force the Kê khai VTVL Desktop App window to full maximized screen so no buttons/tables clip."""
        try:
            hwnd = getattr(win, "handle", None) or win.element_info.handle
            if hwnd and win32gui.IsWindow(hwnd):
                if win32gui.IsIconic(hwnd) or not self._is_window_maximized(hwnd):
                    win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
                    time.sleep(0.15)
                return
        except Exception:
            pass
        try:
            win.maximize()
            time.sleep(0.15)
        except Exception:
            pass

    def _set_topmost(self, win: Any, topmost: bool) -> None:
        try:
            hwnd = getattr(win, "handle", None) or win.element_info.handle
            if hwnd:
                if topmost and (win32gui.IsIconic(hwnd) or not self._is_window_maximized(hwnd)):
                    win32gui.ShowWindow(hwnd, win32con.SW_MAXIMIZE)
                z = win32con.HWND_TOPMOST if topmost else win32con.HWND_NOTOPMOST
                flags = win32con.SWP_NOMOVE | win32con.SWP_NOSIZE | win32con.SWP_SHOWWINDOW
                win32gui.SetWindowPos(hwnd, z, 0, 0, 0, 0, flags)
                if topmost:
                    try:
                        win32gui.SetForegroundWindow(hwnd)
                    except Exception:
                        pass
        except Exception:
            pass

    def _bring_to_front(self, win: Any) -> None:
        """Reliably maximize and bring target window in front of other apps on Windows."""
        self._maximize_window(win)
        self._set_topmost(win, True)
        time.sleep(0.05)
        self._set_topmost(win, False)
        try:
            win.set_focus()
        except Exception:
            pass

    def _find_desktop_pids(self) -> List[int]:
        exe_name = Path(self.config.desktop_exe_path).name.lower()
        pids: List[int] = []
        for p in psutil.process_iter(["pid", "name"]):
            try:
                if (p.info.get("name") or "").lower() == exe_name:
                    pids.append(int(p.info["pid"]))
            except Exception:
                continue
        return pids

    def _attach_window(self, timeout_sec: float = 15.0) -> Optional[UIAWrapper]:
        deadline = time.monotonic() + timeout_sec
        desk = self._get_desktop()
        while time.monotonic() < deadline:
            pids = set(self._find_desktop_pids())
            if pids:
                for w in desk.windows():
                    try:
                        if w.process_id() in pids and w.class_name() == "Tauri Window":
                            return w
                    except Exception:
                        continue
            time.sleep(0.35)
        return None

    def _is_win_alive(self, win: Any) -> bool:
        if win is None:
            return False
        try:
            hwnd = getattr(win, "handle", None) or win.element_info.handle
            return bool(hwnd and win32gui.IsWindow(hwnd))
        except Exception:
            return False

    def ensure_app_connected(self) -> UIAWrapper:
        if self._is_win_alive(self._win):
            self._maximize_window(self._win)
            return self._win
        self._win = None

        win = self._attach_window(timeout_sec=2.0)
        if win is None:
            exe = Path(self.config.desktop_exe_path)
            if not exe.exists():
                raise AutomationError(
                    f"Không tìm thấy phần mềm Kê khai VTVL tại: {exe}",
                    step=WorkflowStep.STEP_3_DESKTOP_LOGIN.value,
                )
            self.logger.info(f"[Desktop] Mở phần mềm Kê khai VTVL: {exe}")
            subprocess.Popen([str(exe)], cwd=str(exe.parent))
            win = self._attach_window(timeout_sec=30.0)
            if win is None:
                raise AutomationError(
                    "Đã khởi chạy vtvl-desktop.exe nhưng không tìm thấy cửa sổ chính (Tauri Window).",
                    step=WorkflowStep.STEP_3_DESKTOP_LOGIN.value,
                )

        self._win = win
        self._maximize_window(self._win)
        # Wait until login screen or workspace actually renders
        # (Note: Tauri DOM keeps hidden 'Đang kiểm tra phiên làm việc…' even when ready!)
        deadline = time.monotonic() + 25.0
        while time.monotonic() < deadline:
            txt = self._collect_texts().lower()
            if any(
                ready in txt
                for ready in (
                    "tên đăng nhập",
                    "nhập 09 biểu",
                    "vào làm việc",
                    "đồng chí đã đăng xuất",
                    "cài đặt máy chủ",
                    "mở khóa",
                    "tài khoản",
                    "đồng bộ dữ liệu",
                )
            ):
                break
            time.sleep(0.35)

        self._bring_to_front(self._win)
        return self._win

    def close(self) -> None:
        """Detach UIA handle WITHOUT closing vtvl-desktop.exe."""
        self._win = None

    def _get_doc(self, timeout_sec: float = 6.0) -> UIAWrapper:
        win = self.ensure_app_connected()
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() <= deadline:
            try:
                docs = win.descendants(control_type="Document")
                if docs:
                    return docs[0]
            except Exception:
                pass
            time.sleep(0.25)
        return win

    def _query_type(self, control_type: str) -> List[UIAWrapper]:
        try:
            return self._get_doc().descendants(control_type=control_type)
        except Exception:
            return []

    def _collect_texts(self) -> str:
        """Fast targeted text collection from Text + Button + Hyperlink controls."""
        parts: List[str] = []
        for ct in ("Text", "Button", "Hyperlink"):
            for el in self._query_type(ct):
                try:
                    t = (el.window_text() or "").strip()
                    if t:
                        parts.append(t)
                except Exception:
                    continue
        return "\n".join(parts)

    def _scroll_into_view(self, ctrl: Any) -> None:
        try:
            ctrl.iface_scroll_item.ScrollIntoView()
            time.sleep(0.25)
        except Exception:
            pass

    def _find_by_type(
        self,
        control_type: str,
        texts: List[str],
        exact: bool = False,
        timeout_sec: float = 8.0,
        allow_offscreen: bool = False,
    ) -> Optional[UIAWrapper]:
        norm_targets = [normalize_text(t).casefold() for t in texts]
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() <= deadline:
            offscreen_fallback: Optional[UIAWrapper] = None
            for el in self._query_type(control_type):
                try:
                    txt = normalize_text(el.window_text() or "").casefold()
                    if not txt:
                        continue
                    matched = (
                        any(txt == tgt for tgt in norm_targets)
                        if exact
                        else any(tgt in txt for tgt in norm_targets)
                    )
                    if not matched:
                        continue
                    rect = el.rectangle()
                    if rect.width() <= 0 or rect.height() <= 0:
                        continue
                    if el.is_visible():
                        return el
                    if allow_offscreen and el.is_enabled() and offscreen_fallback is None:
                        offscreen_fallback = el
                except Exception:
                    continue
            if offscreen_fallback is not None:
                return offscreen_fallback
            time.sleep(0.25)
        return None

    def _find_any(
        self,
        control_types: List[str],
        texts: List[str],
        exact: bool = False,
        timeout_sec: float = 8.0,
    ) -> Optional[UIAWrapper]:
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() <= deadline:
            for ct in control_types:
                found = self._find_by_type(ct, texts, exact=exact, timeout_sec=0.05)
                if found is not None:
                    return found
            time.sleep(0.25)
        return None

    def _visible_edits(self) -> List[UIAWrapper]:
        out: List[UIAWrapper] = []
        for e in self._query_type("Edit"):
            try:
                if not e.is_visible():
                    continue
                rect = e.rectangle()
                if rect.width() > 20 and rect.height() > 10:
                    out.append(e)
            except Exception:
                continue
        out.sort(key=lambda c: (c.rectangle().top, c.rectangle().left))
        return out

    def _find_render_hwnd(self, win: Any) -> Optional[int]:
        """Find WebView2's Chrome_RenderWidgetHostHWND child window for zero-mouse PostMessage clicks."""
        try:
            top_hwnd = getattr(win, "handle", None) or win.element_info.handle
            if not top_hwnd:
                return None
            found: List[int] = []

            def _cb(h: int, _extra: Any) -> None:
                try:
                    if win32gui.GetClassName(h) == "Chrome_RenderWidgetHostHWND":
                        found.append(h)
                except Exception:
                    pass

            win32gui.EnumChildWindows(top_hwnd, _cb, None)
            return found[0] if found else None
        except Exception:
            return None

    def _post_click_webview(self, win: Any, px: int, py: int) -> bool:
        """Send zero-mouse WM_MOUSEMOVE/WM_LBUTTONDOWN/WM_LBUTTONUP directly to WebView2 RenderWidgetHostHWND.
        Works regardless of 4K/DPI scaling, overlapping windows, user mouse movement, or disconnected RDP!
        """
        rwh = self._find_render_hwnd(win)
        if not rwh:
            return False
        try:
            cx, cy = win32gui.ScreenToClient(rwh, (int(px), int(py)))
            lparam = win32api.MAKELONG(cx, cy)
            win32gui.PostMessage(rwh, win32con.WM_MOUSEMOVE, 0, lparam)
            time.sleep(0.05)
            win32gui.PostMessage(rwh, win32con.WM_LBUTTONDOWN, win32con.MK_LBUTTON, lparam)
            time.sleep(0.05)
            win32gui.PostMessage(rwh, win32con.WM_LBUTTONUP, 0, lparam)
            return True
        except Exception:
            return False

    def _click_physical_on_window(self, win: Any, px: int, py: int) -> None:
        """Click (px, py) on target window: prefers zero-mouse PostMessage to WebView2 (immune to RDP/overlap),
        falling back to TOPMOST-guarded pywin32 physical click if not a WebView2 window.
        """
        if self._post_click_webview(win, px, py):
            time.sleep(0.06)
            return
        self._set_topmost(win, True)
        time.sleep(0.08)
        try:
            self._click_physical(px, py)
            time.sleep(0.06)
        finally:
            self._set_topmost(win, False)

    def _click_physical_ctrl(self, ctrl: Any, focus_main: bool = True) -> None:
        """Click the exact center of a UIA control (zero-mouse PostMessage for WebView2, pywin32 fallback for Win32)."""
        r = ctrl.rectangle()
        if r.width() <= 0 or r.height() <= 0:
            raise RuntimeError(f"Control rectangle invalid: {r}")
        px, py = (r.left + r.right) // 2, (r.top + r.bottom) // 2
        if focus_main:
            self._click_physical_on_window(self.ensure_app_connected(), px, py)
        else:
            self._click_physical(px, py)

    def _click(self, ctrl: Any, focus_main: bool = True) -> None:
        """Activate a UIA control reliably on Tauri/WebView2 with ZERO physical mouse movement.
        - Primary: LegacyIAccessible.DoDefaultAction() (proven on Tabs, Hyperlinks, Tài khoản, Đăng xuất, Xóa N dòng).
        - Secondary: UIA InvokePattern / TogglePattern.
        - Fallback: zero-mouse PostMessage to Chrome_RenderWidgetHostHWND.
        """
        ct = ""
        try:
            ct = getattr(ctrl.element_info, "control_type", "") or ""
        except Exception:
            pass

        if ct == "CheckBox":
            try:
                ctrl.iface_toggle.Toggle()
                return
            except Exception:
                pass

        if self._legacy_do_default_action(ctrl):
            return

        for attr, method in (("iface_invoke", "Invoke"), ("iface_toggle", "Toggle")):
            try:
                getattr(getattr(ctrl, attr), method)()
                return
            except Exception:
                continue

        self._click_physical_ctrl(ctrl, focus_main=focus_main)

    def _invoke_button(self, ctrl: Any, focus_main: bool = True) -> None:
        """Activate modal/confirm/offscreen buttons via ScrollIntoView + InvokePattern, then LegacyIAccessible, then PostMessage."""
        self._scroll_into_view(ctrl)
        try:
            ctrl.iface_invoke.Invoke()
            return
        except Exception:
            pass
        if self._legacy_do_default_action(ctrl):
            return
        self._click_physical_ctrl(ctrl, focus_main=focus_main)

    def _get_window_dpi_scale(self, win: Any) -> float:
        try:
            hwnd = getattr(win, "handle", None) or win.element_info.handle
            if hwnd:
                dpi = ctypes.windll.user32.GetDpiForWindow(hwnd)
                if dpi and dpi >= 96:
                    return float(dpi) / 96.0
        except Exception:
            pass
        return 1.0

    def _click_physical(self, px: int, py: int) -> None:
        """Click exact physical screen coordinates (1-pixel DPI-accurate on 4K/200% displays via pywin32)."""
        try:
            win32api.SetCursorPos((int(px), int(py)))
            time.sleep(0.06)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
            time.sleep(0.05)
            win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
        except Exception as exc:
            self.logger.warning(f"[Desktop] SetCursorPos không khả dụng (RDP ẩn/khóa?): {exc}")

    def _read_edit_value(self, ctrl: Any) -> Optional[str]:
        try:
            return str(ctrl.iface_value.CurrentValue or "")
        except Exception:
            return None

    def _post_type_text_webview(self, win: Any, text: str, cur_len: int = 0) -> bool:
        """Clear and type exact text into focused WebView2 input via WM_KEYDOWN/WM_CHAR (zero-focus/RDP-safe)."""
        rwh = self._find_render_hwnd(win)
        if not rwh:
            return False
        try:
            # Move caret to end, then delete existing characters cleanly
            win32gui.PostMessage(rwh, win32con.WM_KEYDOWN, win32con.VK_END, 0)
            win32gui.PostMessage(rwh, win32con.WM_KEYUP, win32con.VK_END, 0)
            time.sleep(0.04)
            back_count = max(cur_len + 10, 45)
            for _ in range(back_count):
                win32gui.PostMessage(rwh, win32con.WM_KEYDOWN, win32con.VK_BACK, 0)
                win32gui.PostMessage(rwh, win32con.WM_KEYUP, win32con.VK_BACK, 0)
            time.sleep(0.08)
            for ch in text:
                win32gui.PostMessage(rwh, win32con.WM_CHAR, ord(ch), 0)
                time.sleep(0.015)
            time.sleep(0.2)
            return True
        except Exception:
            return False

    def _edit_matches(self, cur: Optional[str], expected: str, is_password: bool) -> bool:
        if cur is None:
            return False
        if is_password:
            return len(cur) == len(expected)
        return cur == expected

    def _clear_edit_to_empty(self, ctrl: Any, win: Any, focus_main: bool) -> bool:
        """Actively clear a WebView2/Win32 Edit control and VERIFY len == 0.

        Critical for password fields: proves the field became 100% empty BEFORE typing/pasting
        a new password so stale masked dots of identical length from a previous account can NEVER
        pass as a false match!
        """
        cur = self._read_edit_value(ctrl)
        if cur is not None and len(cur) == 0:
            return True

        for clr_try in range(3):
            if focus_main and win is not None and clr_try >= 1:
                self._bring_to_front(win)
                time.sleep(0.25)
            try:
                r = ctrl.rectangle()
                if r.width() > 0 and r.height() > 0:
                    px, py = (r.left + r.right) // 2, (r.top + r.bottom) // 2
                    if focus_main and win is not None and clr_try == 0:
                        if not self._post_click_webview(win, px, py):
                            self._click_physical(px, py)
                    else:
                        self._click_physical(px, py)
                try:
                    ctrl.set_focus()
                except Exception:
                    pass
            except Exception:
                try:
                    ctrl.set_focus()
                except Exception:
                    pass
            time.sleep(0.2)

            if clr_try == 0 and focus_main and win is not None:
                cur_len = len(self._read_edit_value(ctrl) or "")
                self._post_type_text_webview(win, "", cur_len=max(cur_len + 10, 45))
            else:
                try:
                    self._send_keys("^a{BACKSPACE}")
                    time.sleep(0.2)
                except Exception:
                    pass
                cur_mid = self._read_edit_value(ctrl)
                if cur_mid is not None and len(cur_mid) > 0 and focus_main and win is not None:
                    self._post_type_text_webview(win, "", cur_len=max(len(cur_mid) + 15, 50))

            time.sleep(0.15)
            cur_after = self._read_edit_value(ctrl)
            if cur_after is not None and len(cur_after) == 0:
                return True
        cur_final = self._read_edit_value(ctrl)
        return cur_final is not None and len(cur_final) == 0

    def _paste_into_edit(
        self,
        ctrl: Any,
        value: str,
        focus_main: bool = True,
        verify_len: bool = True,
        is_password: bool = False,
    ) -> bool:
        """Reliably fill a WebView2 or Win32 Edit control (never leaves TK/MK empty, partial, or stale).

        Key safety guarantees:
        - For passwords (is_password=True), ALWAYS clears the field and PROVES len == 0 FIRST
          before entering the password, so stale masked dots of identical length from a previous
          account can NEVER pass as a match!
        - Retries up to 5 times mixing zero-focus WM_CHAR and foreground atomic Ctrl+V clipboard paste.
        - Returns True iff the final value is verified; False if verification failed.
        """
        for attempt in range(5):
            win = self.ensure_app_connected() if focus_main else None
            cur_before = self._read_edit_value(ctrl)
            if verify_len and not is_password and self._edit_matches(cur_before, value, False):
                return True

            # For passwords: PROVE the box is 100% empty (0 chars) before typing/pasting!
            if is_password and verify_len:
                if not self._clear_edit_to_empty(ctrl, win, focus_main):
                    time.sleep(0.35)
                    continue

            # 1. Focus the exact edit box directly inside WebView2 via PostMessage click + UIA set_focus
            if focus_main and win is not None and attempt >= 2:
                self._bring_to_front(win)
                time.sleep(0.3)

            try:
                r = ctrl.rectangle()
                if r.width() > 0 and r.height() > 0:
                    px, py = (r.left + r.right) // 2, (r.top + r.bottom) // 2
                    if focus_main and win is not None and attempt < 2:
                        if not self._post_click_webview(win, px, py):
                            self._click_physical(px, py)
                    else:
                        self._click_physical(px, py)
                try:
                    ctrl.set_focus()
                except Exception:
                    pass
            except Exception:
                try:
                    ctrl.set_focus()
                except Exception:
                    pass
            time.sleep(0.3)

            # 2. Attempts 0-1 (WebView2): zero-focus WM_CHAR; Attempts 2-3: atomic foreground Ctrl+V paste;
            #    Attempt 4: final WM_CHAR / UIA ValuePattern fallback.
            if focus_main and win is not None and attempt < 2:
                cur_now = self._read_edit_value(ctrl) or ""
                self._post_type_text_webview(win, value, cur_len=max(len(cur_now), 32))
            elif attempt < 4:
                try:
                    self._send_keys("^a{BACKSPACE}")
                    time.sleep(0.2)
                    if is_password and len(self._read_edit_value(ctrl) or "") > 0 and focus_main and win is not None:
                        cur_now = self._read_edit_value(ctrl) or ""
                        self._post_type_text_webview(win, value, cur_len=max(len(cur_now), 32))
                    else:
                        try:
                            _clipboard_set_text(value)
                            self._send_keys("^v")
                            time.sleep(0.45)
                        finally:
                            if is_password:
                                _clipboard_clear()
                except Exception:
                    pass
            else:
                if focus_main and win is not None:
                    cur_now = self._read_edit_value(ctrl) or ""
                    self._post_type_text_webview(win, value, cur_len=max(len(cur_now), 32))
                else:
                    try:
                        ctrl.iface_value.SetValue(value)
                        time.sleep(0.4)
                    except Exception:
                        pass

            if not verify_len:
                return True
            cur_after = self._read_edit_value(ctrl)
            if self._edit_matches(cur_after, value, is_password):
                return True
            time.sleep(0.45)
        return False

    def _find_modal_button(
        self,
        texts: List[str],
        exclude_ctrl: Any = None,
        exclude_exact: Optional[List[str]] = None,
        timeout_sec: float = 6.0,
        allow_offscreen: bool = False,
    ) -> Optional[UIAWrapper]:
        """Find confirmation/wizard button (scans from bottom of DOM upward so modals & footers win over toolbar).
        When allow_offscreen=True, also matches enabled buttons scrolled just below the viewport fold (e.g. Step 4 'Kết chuyển vào hồ sơ').
        """
        norm_targets = [normalize_text(t).casefold() for t in texts]
        excl_exact = {normalize_text(x).casefold() for x in (exclude_exact or [])}
        excl_rid = None
        if exclude_ctrl is not None:
            try:
                excl_rid = tuple(exclude_ctrl.element_info.runtime_id)
            except Exception:
                excl_rid = None

        deadline = time.monotonic() + timeout_sec
        while time.monotonic() <= deadline:
            btns = self._query_type("Button")
            offscreen_fallback: Optional[UIAWrapper] = None
            for el in reversed(btns):
                try:
                    if excl_rid is not None and tuple(el.element_info.runtime_id) == excl_rid:
                        continue
                    txt = normalize_text(el.window_text() or "").casefold()
                    if not txt or txt in excl_exact:
                        continue
                    if not any(tgt in txt for tgt in norm_targets) or not el.is_enabled():
                        continue
                    rect = el.rectangle()
                    if rect.width() <= 0 or rect.height() <= 0:
                        continue
                    if el.is_visible():
                        return el
                    if allow_offscreen and offscreen_fallback is None:
                        offscreen_fallback = el
                except Exception:
                    continue
            if offscreen_fallback is not None:
                return offscreen_fallback
            time.sleep(0.25)
        return None

    def capture_screenshot(self, path: Path) -> str:
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            if self._is_win_alive(self._win):
                img = self._win.capture_as_image()
                if img is not None:
                    img.save(str(path))
                    return str(path)
        except Exception:
            pass
        try:
            img = ImageGrab.grab()
            img.save(str(path))
            return str(path)
        except Exception as exc:
            self.logger.warning(f"Không chụp được ảnh màn hình Desktop App: {exc}")
            return ""

    def _wait_idle(self, timeout_sec: Optional[int] = None) -> None:
        deadline = time.monotonic() + (timeout_sec or self.config.action_timeout_sec)
        while time.monotonic() < deadline:
            txt = self._collect_texts().lower()
            if not any(
                b in txt
                for b in ("đang tải dữ liệu", "đang xử lý", "đang kiểm tra", "đang kết chuyển", "đang đồng bộ")
            ):
                break
            time.sleep(0.4)

    def _find_by_automation_id(
        self,
        auto_id: str,
        control_type: str = "Edit",
        visible_only: bool = True,
    ) -> Optional[UIAWrapper]:
        """Find a control by exact live-verified UIA AutomationId (e.g. vtvl-u, vtvl-p, vtvl-cur, vtvl-new, vtvl-re)."""
        for el in self._query_type(control_type):
            try:
                if (getattr(el.element_info, "automation_id", "") or "") != auto_id:
                    continue
                if visible_only:
                    if not el.is_visible():
                        continue
                    rect = el.rectangle()
                    if rect.width() <= 0 or rect.height() <= 0:
                        continue
                return el
            except Exception:
                continue
        return None

    def _get_login_edits(self, allow_fallback: bool = True) -> Tuple[Optional[UIAWrapper], Optional[UIAWrapper]]:
        """Return (username_edit, password_edit), preferring exact AutomationIds vtvl-u / vtvl-p.
        Only falls back to `_visible_edits()` when the 'Đăng nhập' button is actually visible (never on Dashboard!).
        """
        u_edit = self._find_by_automation_id("vtvl-u", "Edit")
        p_edit = self._find_by_automation_id("vtvl-p", "Edit")
        if u_edit is not None and p_edit is not None:
            return u_edit, p_edit
        if allow_fallback and self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=0.1) is not None:
            edits = self._visible_edits()
            if len(edits) >= 2:
                return edits[-2], edits[-1]
        return None, None

    def _is_on_login_screen(self) -> bool:
        links = self._query_type("Hyperlink")
        if any((l.window_text() or "").strip() == "Nhập 09 biểu" for l in links):
            return False
        if self._find_by_automation_id("vtvl-cur", "Edit") is not None or self._find_by_automation_id("vtvl-new", "Edit") is not None:
            return False
        txt_low = self._collect_texts().lower()
        if "đồng chí đã đăng xuất" in txt_low:
            return True
        u_edit, p_edit = self._get_login_edits()
        btn = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=0.1)
        return u_edit is not None and p_edit is not None and btn is not None

    def _handle_lock_screen_if_present(self) -> None:
        txt = self._collect_texts().lower()
        if ("màn khóa" in txt or "mở khóa" in txt) and self._current_password:
            edits = self._visible_edits()
            unlock_btn = self._find_by_type("Button", ["Mở khóa", "Đăng nhập"], timeout_sec=2.0)
            if edits and unlock_btn:
                self.logger.info("[Desktop] Phát hiện màn khóa 15 phút -> tự mở khóa.")
                self._paste_into_edit(edits[-1], self._current_password)
                self._click(unlock_btn)
                self._wait_idle(10)

    def _dismiss_any_open_modal(self) -> None:
        """Close any leftover Desktop modal dialog ('Giữ lại', 'Hủy', 'Đóng') or Windows File dialog."""
        self._dismiss_stale_file_dialog_if_any()
        for label in ("Giữ lại", "Hủy", "Đóng"):
            btn = self._find_by_type("Button", [label], exact=True, timeout_sec=0.25)
            if btn is not None and btn.is_visible() and btn.is_enabled():
                # Avoid clicking window titlebar 'Đóng' (top < 120 px)
                try:
                    if label == "Đóng" and btn.rectangle().top < 130:
                        continue
                except Exception:
                    pass
                self._click(btn)
                time.sleep(0.4)
                break

    def _logout_in_app(self) -> None:
        """Logout current user inside Desktop App WITHOUT closing vtvl-desktop.exe."""
        self._dismiss_any_open_modal()
        self._handle_lock_screen_if_present()
        if self._is_on_login_screen():
            self._current_user = None
            return

        logout_ctrl = self._find_any(["Button", "MenuItem", "Hyperlink"], ["Đăng xuất"], timeout_sec=1.0)
        if logout_ctrl is None:
            acct_btn = self._find_by_type("Button", ["Tài khoản"], exact=True, timeout_sec=4.0)
            if acct_btn:
                self._click(acct_btn)
                time.sleep(0.5)
                logout_ctrl = self._find_any(["Button", "MenuItem", "Hyperlink"], ["Đăng xuất"], timeout_sec=3.0)
                if logout_ctrl is None:
                    self._click_physical_ctrl(acct_btn, focus_main=True)
                    time.sleep(0.5)
                    logout_ctrl = self._find_any(["Button", "MenuItem", "Hyperlink"], ["Đăng xuất"], timeout_sec=3.0)

        if logout_ctrl is None:
            raise AutomationError(
                "Không tìm thấy nút 'Đăng xuất' trong Kê khai VTVL để chuyển tài khoản đơn vị.",
                step=WorkflowStep.STEP_3_DESKTOP_LOGIN.value,
            )

        self._click(logout_ctrl)
        time.sleep(0.6)
        confirm = self._find_modal_button(["Đăng xuất", "Xác nhận", "Đồng ý"], exclude_ctrl=logout_ctrl, timeout_sec=2.0)
        if confirm and not self._is_on_login_screen():
            self._click(confirm)

        deadline = time.monotonic() + 15.0
        while time.monotonic() < deadline:
            if self._is_on_login_screen():
                break
            time.sleep(0.4)

        self._current_user = None
        self._current_password = None

    def _navigate_sidebar(self, label: str, step: str) -> None:
        """Navigate to a sidebar menu item and WAIT patiently until the destination screen finishes rendering.
        Handles app lag cleanly by polling up to 20s and retrying the click once if lag dropped it.
        """
        self._handle_lock_screen_if_present()
        if self._is_on_login_screen():
            raise SessionExpiredError("Phiên đăng nhập Desktop App đã thoát về màn hình đăng nhập.", step=step)

        def _is_target_ready() -> bool:
            low = self._collect_texts().lower()
            if label == "Đồng bộ dữ liệu":
                return "cập nhật từ máy chủ" in low
            if label == "Nhập 09 biểu":
                return len(self._query_type("TabItem")) >= 10
            if label == "Nhập từ Excel":
                return "nhập dữ liệu từ tệp excel" in low or "tải lên và kiểm tra" in low
            if label == "Kiểm tra và gửi":
                if "nhập dữ liệu từ tệp excel" in low:
                    return False
                return any(
                    k in low
                    for k in (
                        "kiểm tra điều kiện",
                        "không còn lỗi phải sửa",
                        "đủ các biểu bắt buộc",
                        "kiểm tra lại",
                        "chưa đủ điều kiện",
                        "lỗi phải sửa",
                    )
                )
            if label == "Giao nộp hồ sơ":
                if "nhập dữ liệu từ tệp excel" in low:
                    return False
                return any(
                    k in low
                    for k in (
                        "giao nộp hồ sơ kê khai",
                        "biên nhận",
                        "mã tra cứu",
                        "lịch sử giao nộp",
                        "chưa đủ điều kiện",
                        "đủ điều kiện giao nộp",
                    )
                )
            if label == "Trang làm việc":
                return "chào đồng chí" in low or "tiến độ 08 bước" in low
            return True

        for nav_try in range(2):
            link = self._find_any(["Hyperlink", "Button", "MenuItem"], [label], exact=True, timeout_sec=10.0)
            if link is None:
                link = self._find_any(["Hyperlink", "Button", "MenuItem"], [label], exact=False, timeout_sec=4.0)
            if link is None:
                raise AutomationError(f"Không tìm thấy mục menu '{label}' trên Desktop App.", step=step)

            if nav_try == 0:
                self._click(link)
            else:
                self._click_physical_ctrl(link, focus_main=True)

            time.sleep(2.2)
            deadline = time.monotonic() + 30.0
            while time.monotonic() < deadline:
                if _is_target_ready():
                    self._wait_idle(25)
                    time.sleep(1.2)
                    return
                time.sleep(0.6)

        # Final settle even if page text varied slightly
        self._wait_idle(25)
        time.sleep(1.5)

    def verify_logged_in_unit_context(self, unit: UnitInput, step: str) -> None:
        self._handle_lock_screen_if_present()
        txt = normalize_text(self._collect_texts())
        has_code = contains_exact_unit_code(txt, unit.unit_code)
        has_name = unit_names_match(unit.excel_meta.unit_name, txt)
        if not has_code and not has_name:
            raise AutomationError(
                f"Xác minh an toàn thất bại: Desktop App không hiển thị đúng đơn vị "
                f"'{unit.unit_code} - {unit.excel_meta.unit_name}'. Dừng toàn bộ để không thao tác nhầm đơn vị!",
                step=step,
            )

    # ------------------------------------------------------------------
    # STEP 3: Login Desktop App & verify unit code, unit name, period
    # ------------------------------------------------------------------
    def step3_login_and_verify(self, unit: UnitInput, preserve_local_if_same_unit: bool = False) -> Dict[str, Any]:
        step = WorkflowStep.STEP_3_DESKTOP_LOGIN.value
        self._just_synced_unit = None
        self.ensure_app_connected()
        self._dismiss_any_open_modal()
        self._handle_lock_screen_if_present()

        if "cài đặt máy chủ" in self._collect_texts().lower():
            edits = self._visible_edits()
            save_btn = self._find_by_type("Button", ["Lưu", "Tiếp tục", "Kết nối"], timeout_sec=4.0)
            if edits and save_btn:
                self._paste_into_edit(edits[0], self.config.web_url)
                self._click(save_btn)
                self._wait_idle(10)

        # If currently logged in:
        # - If preserve_local_if_same_unit=True (resuming Step 6/7/8 after manual work or prior Step 5/6)
        #   AND Desktop App is ALREADY logged into THIS exact unit & period -> keep session WITHOUT
        #   logging out or overwriting local unsaved/imported data from server!
        # - Otherwise, if logged in as a DIFFERENT unit/user -> logout in-app WITHOUT closing app.
        if not self._is_on_login_screen():
            cur_text = normalize_text(self._collect_texts())
            same_user = self._current_user == unit.unit_creds.username
            same_unit = contains_exact_unit_code(cur_text, unit.unit_code) or unit_names_match(unit.excel_meta.unit_name, cur_text)
            same_period = periods_match(cur_text, self.config.period_label)
            if preserve_local_if_same_unit and same_unit and same_period:
                self._current_user = unit.unit_creds.username
                self._current_password = unit.unit_creds.password
                self.logger.info(
                    f"[Bước 3] Desktop App đang mở sẵn đúng đơn vị '{unit.unit_code}' ({unit.excel_meta.unit_name}) "
                    f"-> giữ nguyên phiên hiện tại (không ghi đè dữ liệu cục bộ trên máy)."
                )
                return {"desktop_user": unit.unit_creds.username, "synced_from_server": False}
            if not (same_user and same_unit):
                self.logger.info("[Bước 3] Đăng xuất tài khoản hiện tại trong Desktop App (không đóng app)...")
                self._logout_in_app()

        fresh_logged_in = False
        if self._is_on_login_screen():
            # Post-logout screen renders 'Đồng chí đã đăng xuất...' + 'Đăng nhập lại' ON TOP OF
            # the 2 underlying Edit inputs. ONLY click 'Đăng nhập lại' when the logout banner is actually
            # shown (and 'Đăng nhập' submit button is NOT on top), because a stale hidden 'Đăng nhập lại'
            # button can remain in the UIA tree overlapping the password field!
            cur_login_txt = self._collect_texts().lower()
            has_logout_banner = "đã đăng xuất" in cur_login_txt
            has_submit_login = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=0.4) is not None
            relogin_btn = (
                self._find_by_type("Button", ["Đăng nhập lại"], exact=True, timeout_sec=1.0)
                if (has_logout_banner or not has_submit_login)
                else None
            )
            if relogin_btn is not None:
                self.logger.info("[Bước 3] Phát hiện màn 'Đăng nhập lại' sau đăng xuất -> bấm 'Đăng nhập lại'...")
                self._click(relogin_btn)
                time.sleep(2.5)
                if "đã đăng xuất" in self._collect_texts().lower():
                    self._click_physical_ctrl(relogin_btn, focus_main=True)
                    time.sleep(2.5)

            # Wait patiently for login form inputs to finish mounting cleanly
            time.sleep(1.0)
            get_secret_masker().register_secret(unit.unit_creds.password)
            u_edit, p_edit = self._get_login_edits()
            login_btn = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=8.0)
            if u_edit is None or p_edit is None or login_btn is None:
                raise AutomationError("Không tìm thấy đầy đủ ô Tài khoản / Mật khẩu / nút Đăng nhập trên Desktop App.", step=step)

            # Fill BOTH fields (proving password box was cleared to 0 first) and double-check BOTH simultaneously!
            both_filled = False
            for fill_round in range(3):
                u_edit, p_edit = self._get_login_edits()
                if u_edit is None or p_edit is None:
                    time.sleep(0.4)
                    continue
                u_ok = self._paste_into_edit(u_edit, unit.unit_creds.username, is_password=False)
                p_ok = self._paste_into_edit(p_edit, unit.unit_creds.password, is_password=True)
                time.sleep(0.25)

                u_val = self._read_edit_value(u_edit)
                p_val = self._read_edit_value(p_edit)
                if (
                    u_ok
                    and p_ok
                    and self._edit_matches(u_val, unit.unit_creds.username, False)
                    and self._edit_matches(p_val, unit.unit_creds.password, True)
                ):
                    both_filled = True
                    break
                time.sleep(0.35)

            # Final strict guard: NEVER click 'Đăng nhập' unless BOTH TK and MK are 100% verified AND button enabled!
            u_edit, p_edit = self._get_login_edits()
            u_val = self._read_edit_value(u_edit) if u_edit is not None else ""
            p_val = self._read_edit_value(p_edit) if p_edit is not None else ""
            if (
                not both_filled
                or not self._edit_matches(u_val, unit.unit_creds.username, False)
                or not self._edit_matches(p_val, unit.unit_creds.password, True)
            ):
                raise AutomationError(
                    f"Không điền được đủ Tài khoản/Mật khẩu vào màn hình đăng nhập Desktop App "
                    f"(TK='{u_val or ''}' [{len(u_val or '')}/{len(unit.unit_creds.username)}], "
                    f"MK len={len(p_val or '')}/{len(unit.unit_creds.password)}) — hủy bấm Đăng nhập!",
                    step=step,
                )
            login_btn = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=5.0)
            if login_btn is None or not login_btn.is_enabled():
                raise AutomationError(
                    "Nút 'Đăng nhập' trên Desktop App chưa khả dụng sau khi điền TK/MK.",
                    step=step,
                )

            self.logger.info(
                f"[Bước 3] Đã xác minh điền đủ TK '{unit.unit_creds.username}' & MK ({len(unit.unit_creds.password)} ký tự) -> bấm 'Đăng nhập'..."
            )
            self._click(login_btn)

            # Wait up to action_timeout_sec for workspace sidebar ('Nhập 09 biểu') or 'Vào làm việc'
            deadline = time.monotonic() + self.config.action_timeout_sec
            logged_in = False
            while time.monotonic() < deadline:
                if self._find_by_type("Hyperlink", ["Nhập 09 biểu"], exact=True, timeout_sec=0.1) is not None:
                    logged_in = True
                    break
                if self._find_by_type("Button", ["Vào làm việc"], exact=True, timeout_sec=0.1) is not None:
                    logged_in = True
                    break
                if (
                    self._find_by_automation_id("vtvl-cur", "Edit") is not None
                    or self._find_by_automation_id("vtvl-new", "Edit") is not None
                ):
                    raise AutomationError(
                        f"Tài khoản nhập liệu '{unit.unit_creds.username}' đang bị BẮT BUỘC ĐỔI MẬT KHẨU LẦN ĐẦU trên Desktop App. "
                        f"Hãy chạy Chế độ 1 (Lấy & đổi TK/MK) trước khi nhập liệu!",
                        step=step,
                        detail={"no_retry": True},
                    )
                txt_low = self._collect_texts().lower()
                for bad in [
                    "tạm khóa",
                    "khóa tạm",
                    "bị khóa",
                    "không đúng",
                    "sai mật khẩu",
                    "chưa nhập mật khẩu",
                    "chưa nhập tên đăng nhập",
                    "không tồn tại",
                    "thất bại",
                ]:
                    if bad in txt_low:
                        raise AutomationError(
                            f"Đăng nhập Desktop App tài khoản '{unit.unit_creds.username}' thất bại ('{bad}').",
                            step=step,
                            detail={
                                "no_retry": bad
                                in ("tạm khóa", "khóa tạm", "bị khóa", "không đúng", "sai mật khẩu", "không tồn tại")
                            },
                        )
                time.sleep(0.5)

            if not logged_in:
                raise AutomationError(f"Quá thời gian chờ đăng nhập Desktop App cho '{unit.unit_creds.username}'.", step=step)

            self._current_user = unit.unit_creds.username
            self._current_password = unit.unit_creds.password
            fresh_logged_in = True

        # Handle 'Chọn đơn vị và kỳ kê khai' screen if present
        enter_btn = self._find_by_type("Button", ["Vào làm việc"], exact=True, timeout_sec=2.0)
        if enter_btn:
            screen_txt = normalize_text(self._collect_texts())
            if not contains_exact_unit_code(screen_txt, unit.unit_code) and not unit_names_match(unit.excel_meta.unit_name, screen_txt):
                raise AutomationError(
                    f"Tài khoản '{unit.unit_creds.username}' đăng nhập NHẦM ĐƠN VỊ! "
                    f"Kỳ vọng '{unit.unit_code} - {unit.excel_meta.unit_name}'.",
                    step=step,
                )
            combos = [c for c in self._query_type("ComboBox") if c.is_visible()]
            if combos:
                cb = combos[-1]
                cur_val = normalize_text(cb.window_text() or "")
                if not periods_match(cur_val, self.config.period_label):
                    self._click(cb)
                    time.sleep(0.4)
                    opt = self._find_any(["ListItem", "MenuItem", "Text"], [self.config.period_label, unit.excel_meta.period_text[:10]], timeout_sec=4.0)
                    if not opt:
                        raise AutomationError(f"Không tìm thấy Kỳ kê khai '{self.config.period_label}'.", step=step)
                    self._click(opt)
                    time.sleep(0.3)
            self._click(enter_btn)
            self._wait_idle(15)

        ws_text = normalize_text(self._collect_texts())
        if not contains_exact_unit_code(ws_text, unit.unit_code) and not unit_names_match(unit.excel_meta.unit_name, ws_text):
            raise AutomationError(
                f"Đơn vị đang mở trên Desktop App KHÔNG KHỚP '{unit.unit_code} - {unit.excel_meta.unit_name}'.",
                step=step,
            )
        if not periods_match(ws_text, self.config.period_label):
            raise AutomationError(
                f"Kỳ kê khai trên Desktop App KHÔNG KHỚP kỳ cấu hình '{self.config.period_label}'.",
                step=step,
            )

        self.logger.info(
            f"[Bước 3] Đã đăng nhập Desktop App đúng đơn vị '{unit.unit_code}' ({unit.excel_meta.unit_name}), kỳ khớp '{self.config.period_label}'."
        )

        # User rule: Immediately update from server after EVERY Desktop App login!
        synced_now = False
        if fresh_logged_in:
            self.logger.info(f"[Bước 3] Ngay sau khi đăng nhập -> tự động 'Cập nhật từ máy chủ' cho '{unit.unit_code}'...")
            self._sync_from_server(unit, step)
            self._just_synced_unit = unit.unit_code
            synced_now = True

        return {"desktop_user": unit.unit_creds.username, "synced_from_server": synced_now}

    # ------------------------------------------------------------------
    # STEP 4: Sync data from server
    # ------------------------------------------------------------------
    def _sync_from_server(self, unit: UnitInput, step: str) -> None:
        self.verify_logged_in_unit_context(unit, step)
        self._navigate_sidebar("Đồng bộ dữ liệu", step)

        pull_btn = self._find_by_type("Button", ["Cập nhật từ máy chủ"], exact=True, timeout_sec=12.0)
        if pull_btn is None:
            raise AutomationError("Không tìm thấy nút 'Cập nhật từ máy chủ' trong Đồng bộ dữ liệu.", step=step)

        self._click(pull_btn)
        time.sleep(1.8)
        # If a confirmation dialog appears (e.g. 'Cập nhật từ máy chủ sẽ ghi đè...'), confirm it
        confirm_pull = self._find_modal_button(
            ["Cập nhật từ máy chủ", "Xác nhận", "Đồng ý", "Tiếp tục"],
            exclude_ctrl=pull_btn,
            timeout_sec=3.5,
        )
        if confirm_pull is not None:
            self._invoke_button(confirm_pull, focus_main=True)
        time.sleep(3.5)

        deadline = time.monotonic() + self.config.sync_timeout_sec
        while time.monotonic() < deadline:
            txt_low = self._collect_texts().lower()
            for net_err in ["lỗi mạng", "không thể kết nối", "mất kết nối", "network error", "failed to fetch", "timeout"]:
                if net_err in txt_low:
                    raise NetworkError(f"Đồng bộ dữ liệu báo lỗi mạng ('{net_err}').", step=step)

            still_syncing = "đang đồng bộ" in txt_low or "đang tải dữ liệu" in txt_low or "đang cập nhật" in txt_low
            btn_now = self._find_by_type("Button", ["Cập nhật từ máy chủ"], exact=True, timeout_sec=0.3)
            btn_enabled = btn_now.is_enabled() if btn_now else False

            if not still_syncing and btn_enabled:
                if "thất bại" in txt_low and "thành công" not in txt_low:
                    raise AutomationError("Đồng bộ dữ liệu từ máy chủ báo thất bại.", step=step)
                self.logger.info(f"[Đồng bộ] Cập nhật từ máy chủ hoàn tất cho '{unit.unit_code}'.")
                return
            time.sleep(0.8)

        raise NetworkError(f"Quá thời gian chờ ({self.config.sync_timeout_sec}s) đồng bộ từ máy chủ.", step=step)

    def step4_sync_from_server(self, unit: UnitInput) -> None:
        step = WorkflowStep.STEP_4_DESKTOP_SYNC.value
        if self._just_synced_unit == unit.unit_code:
            self._just_synced_unit = None
            self.logger.info(
                f"[Bước 4] Đã đồng bộ 'Cập nhật từ máy chủ' ngay sau khi đăng nhập cho '{unit.unit_code}' -> hoàn tất Bước 4."
            )
            return
        self._sync_from_server(unit, step)

    # ------------------------------------------------------------------
    # STEP 5: Delete old data in strict reverse dependency order
    # ------------------------------------------------------------------
    def _read_total_rows_badge(self) -> Optional[int]:
        """Read exact row count from live v1.2.39 pill button 'Tất cả <N>' (supports thousands dots e.g. 'Tất cả 1.356')."""
        for b in self._query_type("Button"):
            try:
                t = normalize_text(b.window_text() or "")
                m = TOTAL_ROWS_BTN_REGEX.match(t)
                if m:
                    return _parse_vn_int(m.group(1))
            except Exception:
                continue
        return None

    def _count_checkbox_rows(self) -> Tuple[Optional[UIAWrapper], List[UIAWrapper]]:
        cbs = []
        for c in self._query_type("CheckBox"):
            try:
                if c.is_visible() and c.rectangle().width() > 0:
                    cbs.append(c)
            except Exception:
                continue
        if not cbs:
            return None, []
        cbs.sort(key=lambda c: (c.rectangle().top, c.rectangle().left))
        return cbs[0], cbs[1:]

    def _get_grid_row_count(self) -> int:
        badge_cnt = self._read_total_rows_badge()
        if badge_cnt is not None:
            return badge_cnt
        dgs = self._query_type("DataGrid")
        if dgs:
            try:
                items = dgs[0].children()
                return max(0, len(items) - 1)
            except Exception:
                pass
        _, row_cbs = self._count_checkbox_rows()
        return len(row_cbs)

    def _find_delete_n_rows_button(self) -> Tuple[Optional[UIAWrapper], int]:
        """Locate the toolbar button 'Xóa <N> dòng' (supports thousands dots e.g. 'Xóa 1.356 dòng')."""
        for b in self._query_type("Button"):
            try:
                t = normalize_text(b.window_text() or "")
                m = DELETE_N_ROWS_BTN_REGEX.match(t)
                if m and b.is_visible():
                    return b, _parse_vn_int(m.group(1))
            except Exception:
                continue
        return None, 0

    def _is_grid_skeleton_loading(self) -> bool:
        """Detect live v1.2.39 skeleton table loader (`StatusBar` with class `sk-wrap sk-table`)."""
        for sb in self._query_type("StatusBar"):
            try:
                cls = (sb.element_info.class_name or "").lower()
                if "sk-table" in cls or "sk-wrap" in cls:
                    if sb.is_visible() and sb.rectangle().height() > 50:
                        return True
            except Exception:
                continue
        return False

    def _wait_for_grid_loaded(self, timeout_sec: float = 25.0) -> None:
        """Wait patiently until any skeleton loader (`sk-wrap sk-table`) disappears AND the Glide
        DataGrid (or empty/read-only state) finishes mounting after switching tabs.
        """
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() < deadline:
            if self._is_grid_skeleton_loading():
                time.sleep(0.5)
                continue
            if self._query_type("DataGrid"):
                time.sleep(1.0)
                return
            badge = self._read_total_rows_badge()
            if badge == 0:
                time.sleep(0.6)
                return
            low = self._collect_texts().lower()
            if any(k in low for k in ("tự tổng hợp", "chưa có dữ liệu", "không có dòng", "b2 tổng hợp")):
                time.sleep(0.6)
                return
            time.sleep(0.5)

    def _select_all_rows_in_grid(self, form_key: str, step: str) -> Tuple[UIAWrapper, int]:
        """Select all rows on the current form via the header checkbox (supports Glide Data Grid canvas & UIA CheckBox).
        Returns (delete_button, selected_count).
        """
        # 1. Already selected?
        del_n_btn, sel_cnt = self._find_delete_n_rows_button()
        if del_n_btn is not None and sel_cnt > 0:
            return del_n_btn, sel_cnt

        # Wait patiently for skeleton loader (`sk-wrap sk-table`) to finish and DataGrid to mount!
        self._wait_for_grid_loaded(timeout_sec=25.0)

        # 2. Live v1.2.39 Glide Data Grid (<canvas> = DataGrid.parent() Image control)
        dgs = self._query_type("DataGrid")
        if dgs:
            win = self.ensure_app_connected()
            scale = self._get_window_dpi_scale(win)
            canvas = dgs[0].parent()
            cr = canvas.rectangle()

            # Allow newly mounted canvas to finish painting before clicking header checkbox
            time.sleep(1.0)
            # Cover BOTH tall 2-line wrapped headers (e.g. D2/B1: checkbox center ~dx=20, dy=38 CSS px)
            # AND standard 1-line headers (~dx=17, dy=24 CSS px).
            brought_front = False
            for idx_pt, (dx_css, dy_css) in enumerate(((20, 38), (20, 24), (20, 46), (17, 30), (17, 18))):
                # If WebView2 was occluded behind another window, React paint can throttle past 3s.
                # Bring Desktop App to front on retry and re-check BEFORE clicking so we never untick!
                if idx_pt >= 1 and not brought_front:
                    brought_front = True
                    try:
                        self._bring_to_front(win)
                        time.sleep(0.7)
                    except Exception:
                        pass
                    del_n_btn, sel_cnt = self._find_delete_n_rows_button()
                    if del_n_btn is not None and sel_cnt > 0:
                        return del_n_btn, sel_cnt

                px = int(cr.left + round(dx_css * scale))
                py = int(cr.top + round(dy_css * scale))
                self._click_physical_on_window(win, px, py)

                # Poll up to 4.0s so a large grid (1.356+ rows) or laggy WebView2 never gets double-clicked & unticked!
                poll_end = time.monotonic() + 4.0
                while time.monotonic() < poll_end:
                    time.sleep(0.35)
                    del_n_btn, sel_cnt = self._find_delete_n_rows_button()
                    if del_n_btn is not None and sel_cnt > 0:
                        return del_n_btn, sel_cnt

        # 3. Fallback: standard UIA CheckBox header
        hdr_cb, _ = self._count_checkbox_rows()
        if hdr_cb is not None:
            self._click(hdr_cb)
            time.sleep(0.45)
            del_n_btn, sel_cnt = self._find_delete_n_rows_button()
            if del_n_btn is not None and sel_cnt > 0:
                return del_n_btn, sel_cnt
            _, refreshed_rows = self._count_checkbox_rows()
            sel_cnt = sum(1 for c in refreshed_rows if c.get_toggle_state() == 1)
            if sel_cnt > 0:
                del_btn = self._find_by_type("Button", ["Xóa dòng"], exact=False, timeout_sec=4.0)
                if del_btn is not None:
                    return del_btn, sel_cnt

        raise AutomationError(
            f"Biểu '{form_key}' còn dữ liệu nhưng không chọn được toàn bộ dòng qua ô tích tiêu đề (không xuất hiện nút 'Xóa N dòng').",
            step=step,
        )

    def _is_tab_selected(self, tab: Any) -> bool:
        try:
            return bool(tab.iface_selection_item.CurrentIsSelected == 1)
        except Exception:
            return False

    def _select_form_tab(self, labels: List[str], form_key: str, step: str, optional: bool = False) -> bool:
        """Switch to the exact TabItem in 'Nhập 09 biểu' and VERIFY CurrentIsSelected == 1.
        Uses zero-mouse LegacyIAccessible.DoDefaultAction() first, falling back to DPI-accurate physical click.
        """
        for attempt in range(5):
            tab = self._find_by_type("TabItem", labels, exact=True, timeout_sec=3.0)
            if tab is None:
                tab = self._find_any(["TabItem", "Button"], labels, exact=False, timeout_sec=2.0)
            if tab is None:
                if optional:
                    return False
                raise AutomationError(f"Không tìm thấy tab biểu '{form_key}' ({labels[0]}).", step=step)

            if self._is_tab_selected(tab):
                self._wait_for_grid_loaded(timeout_sec=25.0)
                time.sleep(0.8)
                return True

            if attempt < 3:
                if not self._legacy_do_default_action(tab):
                    self._click_physical_ctrl(tab, focus_main=True)
            else:
                self._click_physical_ctrl(tab, focus_main=True)

            # Poll up to 6.0s for React tab state to become CurrentIsSelected == 1, then wait for grid + settle
            poll_end = time.monotonic() + 6.0
            while time.monotonic() < poll_end:
                time.sleep(0.4)
                fresh = self._find_by_type("TabItem", labels, exact=True, timeout_sec=1.5)
                if fresh is not None and self._is_tab_selected(fresh):
                    self._wait_idle(20)
                    self._wait_for_grid_loaded(timeout_sec=25.0)
                    time.sleep(1.0)
                    return True

        raise AutomationError(
            f"Đã bấm tab biểu '{form_key}' ({labels[0]}) 5 lần nhưng giao diện không chuyển sang biểu này. Dừng để tránh thao tác nhầm biểu!",
            step=step,
        )

    def step5_delete_old_data(self, unit: UnitInput) -> Dict[str, int]:
        step = WorkflowStep.STEP_5_DESKTOP_DELETE.value
        self.verify_logged_in_unit_context(unit, step)
        self.logger.info("[Bước 5] Đang mở 'Nhập 09 biểu'...")
        self._navigate_sidebar("Nhập 09 biểu", step)

        # Close any leftover delete-confirmation modal ('Giữ lại') if open
        keep_btn = self._find_by_type("Button", ["Giữ lại"], exact=True, timeout_sec=0.5)
        if keep_btn is not None:
            self._click(keep_btn)
            time.sleep(0.4)

        # Ensure profile is editable (not read-only)
        page_txt = self._collect_texts().lower()
        if any(
            ro in page_txt
            for ro in ("không được giao sửa biểu này", "biểu chỉ xem", "hồ sơ đã giao nộp", "không thể chỉnh sửa")
        ):
            raise AutomationError(
                "Hồ sơ trong 'Nhập 09 biểu' đang ở chế độ CHỈ XEM (chưa được trả lại hoặc đã giao nộp lên cấp trên). Dừng bước này!",
                step=step,
            )

        deleted_summary: Dict[str, int] = {}

        for form_spec in DELETE_FORM_ORDER:
            key = form_spec["key"]
            labels = form_spec["labels"]
            optional_delete = form_spec["optional_delete"]

            self.logger.info(f"[Bước 5] Chuyển sang biểu '{key}' ({labels[0]})...")
            opened = self._select_form_tab(labels, key, step, optional=optional_delete)
            if not opened:
                self.logger.info(f"[Bước 5] Biểu '{key}' không hiển thị -> bỏ qua theo quy tắc.")
                deleted_summary[key] = 0
                continue

            cur_txt_low = self._collect_texts().lower()
            del_btn = self._find_by_type("Button", ["Xóa dòng"], exact=False, timeout_sec=1.5)
            del_n_existing, _ = self._find_delete_n_rows_button()
            if optional_delete and (
                "tự tổng hợp từ b2 chi tiết" in cur_txt_low
                or "không cần nhập" in cur_txt_low
                or (del_btn is None and del_n_existing is None)
                or (del_btn is not None and not del_btn.is_enabled() and del_n_existing is None)
            ):
                self.logger.info(
                    f"[Bước 5] Biểu '{key}' (B2 tổng hợp) do hệ thống tự tính / không xóa trực tiếp -> bỏ qua, chuyển sang B2 chi tiết."
                )
                deleted_summary[key] = 0
                continue

            total_deleted = 0
            safety_rounds = 0
            while True:
                safety_rounds += 1
                if safety_rounds > 30:
                    raise AutomationError(f"Vượt quá 30 vòng xóa an toàn tại biểu '{key}'.", step=step)

                before_count = self._get_grid_row_count()
                if before_count == 0:
                    break

                del_action_btn, selected_cnt = self._select_all_rows_in_grid(key, step)
                if not del_action_btn.is_enabled():
                    raise AutomationError(f"Nút 'Xóa {selected_cnt} dòng' không khả dụng tại biểu '{key}'.", step=step)

                del_btn_label = normalize_text(del_action_btn.window_text() or "")
                dotted_cnt = f"{selected_cnt:,}".replace(",", ".")
                confirm_labels: List[str] = []
                for lbl in (
                    del_btn_label,
                    f"Xóa {dotted_cnt} dòng",
                    f"Xóa {selected_cnt} dòng",
                    "Xác nhận xóa",
                    "Xác nhận",
                    "Đồng ý",
                    "Xóa",
                ):
                    if lbl and lbl not in confirm_labels:
                        confirm_labels.append(lbl)

                self.logger.info(f"[Bước 5] Biểu '{key}': đã chọn {selected_cnt}/{before_count} dòng -> bấm '{del_btn_label or del_action_btn.window_text()}'...")
                # Open delete modal via zero-mouse LegacyIAccessible/Invoke, fallback to PostMessage
                self._legacy_do_default_action(del_action_btn)
                time.sleep(0.8)
                confirm_btn = self._find_modal_button(
                    confirm_labels,
                    exclude_ctrl=del_action_btn,
                    exclude_exact=["Xóa dòng"],
                    timeout_sec=4.0,
                )
                if confirm_btn is None and self._get_grid_row_count() >= before_count:
                    self._click_physical_ctrl(del_action_btn, focus_main=True)
                    time.sleep(0.8)
                    confirm_btn = self._find_modal_button(
                        confirm_labels,
                        exclude_ctrl=del_action_btn,
                        exclude_exact=["Xóa dòng"],
                        timeout_sec=7.0,
                    )
                if confirm_btn is not None:
                    # Proven zero-mouse modal confirm via UIA Invoke (works even when RDP is inactive!)
                    self._invoke_button(confirm_btn, focus_main=True)
                    time.sleep(1.8 if before_count < 500 else 2.8)
                    still_modal = self._find_modal_button(
                        confirm_labels[:-1],
                        exclude_ctrl=del_action_btn,
                        exclude_exact=["Xóa dòng"],
                        timeout_sec=0.8,
                    )
                    if still_modal is not None:
                        self._click_physical_ctrl(still_modal, focus_main=True)
                        time.sleep(1.5)

                delete_timeout = max(self.config.action_timeout_sec, 120) if before_count >= 500 else self.config.action_timeout_sec
                deadline = time.monotonic() + delete_timeout
                after_count = before_count
                while time.monotonic() < deadline:
                    time.sleep(0.8)
                    after_count = self._get_grid_row_count()
                    if after_count < before_count:
                        break

                if after_count >= before_count:
                    raise AutomationError(
                        f"Xóa dữ liệu biểu '{key}' thất bại (trước={before_count}, sau={after_count}). "
                        f"Dừng toàn bộ, không xóa biểu phụ thuộc phía trước!",
                        step=step,
                    )
                total_deleted += (before_count - after_count)
                time.sleep(1.0)

            final_cnt = self._get_grid_row_count()
            if final_cnt != 0:
                raise AutomationError(f"Biểu '{key}' vẫn còn {final_cnt} dòng sau khi xóa.", step=step)

            deleted_summary[key] = total_deleted
            self.logger.info(f"[Bước 5] Biểu '{key}': đã xóa sạch {total_deleted} dòng (còn 0).")

        # FINAL ZERO-MISSED-ROW AUDIT: re-verify EVERY deletable form has 0 rows remaining!
        self.logger.info("[Bước 5] Hậu kiểm toàn bộ 10 biểu để chắc chắn không còn sót bất kỳ dòng nào...")
        leftovers: List[str] = []
        for form_spec in DELETE_FORM_ORDER:
            if form_spec["optional_delete"]:
                continue
            key = form_spec["key"]
            labels = form_spec["labels"]
            self._select_form_tab(labels, key, step, optional=False)
            rem = self._get_grid_row_count()
            if rem != 0:
                leftovers.append(f"{key} còn {rem} dòng")

        if leftovers:
            raise AutomationError(
                f"Hậu kiểm Bước 5 phát hiện vẫn còn dữ liệu chưa xóa hết: {', '.join(leftovers)}. Dừng toàn bộ!",
                step=step,
            )

        self.logger.info("[Bước 5] Hậu kiểm hoàn tất: 10/10 biểu đều còn 0 dòng (không sót bất kỳ dòng/cột nào).")
        return deleted_summary

    # ------------------------------------------------------------------
    # STEP 6: Import Excel & commit into profile (live-verified v1.2.39 labels)
    # ------------------------------------------------------------------
    def _is_file_open_dialog_window(self, w: Any, desktop_pids: set[int]) -> bool:
        """Strictly verify that `w` is a Windows Open File dialog (#32770) belonging to vtvl-desktop.exe
        (or containing Win32 file-name input aid='1148'), NEVER an unrelated Chrome/Explorer/Office window!
        """
        try:
            cls = w.class_name() or ""
            if cls != "#32770":
                return False
            pid = 0
            try:
                pid = int(w.process_id())
            except Exception:
                pid = 0
            if desktop_pids and pid in desktop_pids:
                return True
            t = (w.window_text() or "").strip().lower()
            if not any(k in t for k in ("open", "mở", "chọn tệp", "chọn file", "select file")):
                return False
            # Confirm it actually has the standard Win32 File Name edit box (aid == "1148")
            for d in w.descendants(control_type="Edit"):
                try:
                    if getattr(d.element_info, "automation_id", "") == "1148":
                        return True
                except Exception:
                    continue
        except Exception:
            return False
        return False

    def _find_open_file_dialog(self, timeout_sec: float = 12.0, launch_if_closed: bool = False) -> Optional[Any]:
        """Find Windows File Open dialog (#32770) owned by vtvl-desktop.exe.
        NEVER launches vtvl-desktop.exe when `launch_if_closed=False` (safe for error cleanup!).
        """
        desktop_pids = set(self._find_desktop_pids())
        if not launch_if_closed and not self._is_win_alive(self._win) and not desktop_pids:
            return None

        deadline = time.monotonic() + timeout_sec
        desk = self._get_desktop()
        while time.monotonic() <= deadline:
            desktop_pids = set(self._find_desktop_pids())
            # 1. Child modal dialogs of vtvl-desktop.exe (primary in Tauri/WebView2!)
            try:
                win = self.ensure_app_connected() if launch_if_closed else (self._win if self._is_win_alive(self._win) else None)
                if win is not None:
                    for ch in win.children():
                        try:
                            if (ch.class_name() or "") == "#32770":
                                return ch
                        except Exception:
                            continue
            except Exception:
                pass
            # 2. Fallback: top-level #32770 owned by vtvl-desktop.exe or strictly verified File Open dialog
            try:
                for w in desk.windows():
                    if self._is_file_open_dialog_window(w, desktop_pids):
                        return w
            except Exception:
                pass
            if timeout_sec <= 0.35:
                break
            time.sleep(0.35)
        return None

    def _dismiss_stale_file_dialog_if_any(self) -> None:
        """Dismiss any leftover Windows File Open dialog WITHOUT ever launching vtvl-desktop.exe."""
        if not self._is_win_alive(self._win) and not self._find_desktop_pids():
            return
        dlg = self._find_open_file_dialog(timeout_sec=0.3, launch_if_closed=False)
        if dlg is None:
            return
        try:
            for b in dlg.descendants(control_type="Button"):
                if getattr(b.element_info, "automation_id", "") == "2":
                    b.iface_invoke.Invoke()
                    time.sleep(0.4)
                    return
        except Exception:
            pass

    def _interact_windows_file_dialog(self, file_path: str, timeout_sec: float = 12.0) -> None:
        dlg = self._find_open_file_dialog(timeout_sec=timeout_sec, launch_if_closed=True)
        if dlg is None:
            raise AutomationError("Không thấy hộp thoại Windows chọn file Excel.", step=WorkflowStep.STEP_6_DESKTOP_IMPORT.value)

        fname_edit = None
        for d in dlg.descendants(control_type="Edit"):
            try:
                if getattr(d.element_info, "automation_id", "") == "1148" or "file name" in (d.window_text() or "").lower():
                    fname_edit = d
                    break
            except Exception:
                continue
        if fname_edit is None:
            edits = [d for d in dlg.descendants(control_type="Edit") if d.is_visible()]
            if edits:
                fname_edit = edits[-1]
        if fname_edit is None:
            raise AutomationError("Không tìm thấy ô nhập đường dẫn trong hộp thoại mở file.", step=WorkflowStep.STEP_6_DESKTOP_IMPORT.value)

        # Prefer zero-mouse Win32 ValuePattern + exact Open button (aid == "1", NOT ComboBox DropDown!)
        set_ok = False
        try:
            fname_edit.iface_value.SetValue(file_path)
            time.sleep(0.4)
            cur = self._read_edit_value(fname_edit)
            if cur and Path(file_path).name.lower() in cur.lower():
                set_ok = True
        except Exception:
            set_ok = False

        if not set_ok:
            self._bring_to_front(dlg)
            time.sleep(0.3)
            self._paste_into_edit(fname_edit, file_path, focus_main=False)
            time.sleep(0.3)

        open_clicked = False
        # Pass 1: strictly match automation_id == "1" (the true Win32 IDOK Open button!)
        for b in dlg.descendants(control_type="Button"):
            try:
                if getattr(b.element_info, "automation_id", "") == "1":
                    b.iface_invoke.Invoke()
                    open_clicked = True
                    break
            except Exception:
                continue
        # Pass 2: fallback by text excluding DropDown arrows
        if not open_clicked:
            for b in dlg.descendants(control_type="Button"):
                try:
                    aid = getattr(b.element_info, "automation_id", "")
                    bt = normalize_text(b.window_text() or "").lower()
                    if aid != "DropDown" and bt in ("open", "mở", "&open"):
                        b.iface_invoke.Invoke()
                        open_clicked = True
                        break
                except Exception:
                    continue
        if not open_clicked:
            self._send_keys("{ENTER}")
        time.sleep(1.5)

    def step6_import_excel(self, unit: UnitInput) -> Dict[str, Any]:
        step = WorkflowStep.STEP_6_DESKTOP_IMPORT.value
        self._dismiss_stale_file_dialog_if_any()
        self.verify_logged_in_unit_context(unit, step)
        self.logger.info(f"[Bước 6] Mở 'Nhập từ Excel' và nạp file '{unit.excel_meta.file_name}'...")
        self._navigate_sidebar("Nhập từ Excel", step)

        # If a previous unfinished import session is still open at Step 4 ('Quay lại' + 'Kết chuyển vào hồ sơ')
        # or Step 3 ('Xem kết quả' + 'Nạp lại tệp đã sửa'), reset cleanly back to Step 1 ('Chọn tệp')!
        back_btn = self._find_by_type("Button", ["Quay lại"], exact=True, timeout_sec=1.0, allow_offscreen=True)
        if back_btn is not None and self._find_by_type(
            "Button", ["Kết chuyển vào hồ sơ"], exact=True, timeout_sec=0.3, allow_offscreen=True
        ) is not None:
            self.logger.info("[Bước 6] Phát hiện phiên kết chuyển cũ đang mở dở -> bấm 'Quay lại'...")
            self._invoke_button(back_btn, focus_main=True)
            time.sleep(1.0)

        reset_btn = self._find_by_type(
            "Button",
            ["Nạp lại tệp đã sửa", "Nhập tệp khác", "Nhập tệp mới", "Chọn tệp khác", "Tải tệp khác", "Nhập mới", "Bắt đầu lại"],
            timeout_sec=1.5,
            allow_offscreen=True,
        )
        if reset_btn is not None:
            self.logger.info(f"[Bước 6] Phát hiện phiên kiểm tra Excel cũ -> bấm '{reset_btn.window_text()}' để chọn tệp mới...")
            self._invoke_button(reset_btn, focus_main=True)
            time.sleep(1.2)

        # Live-verified dropzone button: "Kéo thả tệp Excel vào đây hoặc bấm để chọn tệp..."
        # Use allow_offscreen=True + _invoke_button so smaller screens (1366x768 / 125%-150% DPI) scroll cleanly!
        choose_btn = self._find_by_type(
            "Button",
            ["bấm để chọn tệp", "Kéo thả tệp Excel", "Chọn tệp", "Chọn file"],
            timeout_sec=10.0,
            allow_offscreen=True,
        )
        if choose_btn is None:
            raise AutomationError("Không tìm thấy vùng/nút chọn file Excel trong màn 'Nhập từ Excel'.", step=step)

        self._invoke_button(choose_btn, focus_main=True)
        try:
            self._interact_windows_file_dialog(unit.excel_meta.file_path, timeout_sec=10.0)
        except AutomationError:
            # Fallback to PostMessage / physical click if WebView2 file chooser required mouse activation
            self._scroll_into_view(choose_btn)
            self._click_physical_ctrl(choose_btn, focus_main=True)
            self._interact_windows_file_dialog(unit.excel_meta.file_path, timeout_sec=15.0)
        time.sleep(2.5)

        # Verify exact Excel filename RIGHT HERE on Step 1 ('Chọn tệp') before clicking 'Tải lên và kiểm tra'
        # Poll patiently up to 12s for laggy PCs after the Windows File dialog closes.
        fname_confirmed = False
        fname_deadline = time.monotonic() + 12.0
        while time.monotonic() < fname_deadline:
            pre_upload_body = normalize_text(self._collect_texts())
            if unit.excel_meta.file_name.lower() in pre_upload_body.lower():
                fname_confirmed = True
                break
            time.sleep(0.5)
        if not fname_confirmed:
            raise AutomationError(
                f"Không xác nhận được tên file '{unit.excel_meta.file_name}' sau khi chọn tệp trong 'Nhập từ Excel'.",
                step=step,
            )

        # Click live-verified validate button: "Tải lên và kiểm tra" (allow_offscreen=True for 1366x768 / 125%-150% DPI!)
        val_btn = self._find_by_type(
            "Button",
            ["Tải lên và kiểm tra", "Kiểm tra tệp", "Kiểm tra"],
            timeout_sec=15.0,
            allow_offscreen=True,
        )
        if val_btn is None or not val_btn.is_enabled():
            raise AutomationError(
                f"Không tìm thấy hoặc nút 'Tải lên và kiểm tra' đang bị khóa cho file '{unit.excel_meta.file_name}'.",
                step=step,
            )
        self.logger.info(f"[Bước 6] Đã xác nhận file '{unit.excel_meta.file_name}' -> bấm 'Tải lên và kiểm tra'...")
        self._invoke_button(val_btn, focus_main=True)
        time.sleep(3.5)  # Give laggy app ample time to enter validation state before polling

        # Wait until Step 3 ('Xem kết quả') finishes rendering:
        # Look for 'Tổng số dòng kiểm tra' + 'Số dòng còn lỗi phải sửa' OR enabled 'Tiếp tục kết chuyển' button.
        deadline = time.monotonic() + self.config.import_timeout_sec
        val_click_retried = False
        val_click_ts = time.monotonic()
        raw_texts: List[str] = []
        body = ""
        commit_btn: Optional[UIAWrapper] = None
        while time.monotonic() < deadline:
            raw_texts = [
                normalize_text(t.window_text() or "")
                for t in self._query_type("Text")
                if (t.window_text() or "").strip()
            ]
            body = "\n".join(raw_texts)
            low = body.lower()
            for net_err in ("lỗi mạng", "mất kết nối", "failed to fetch", "không thể kết nối"):
                if net_err in low:
                    raise NetworkError(f"Lỗi mạng khi tải lên và kiểm tra Excel ('{net_err}').", step=step)
            if any(
                bad in low
                for bad in ("tệp không hợp lệ", "không đọc được tệp", "tải lên thất bại", "kiểm tra thất bại")
            ):
                raise AutomationError(
                    f"Hệ thống từ chối file Excel '{unit.excel_meta.file_name}' khi tải lên kiểm tra.",
                    step=step,
                    detail={"screen_excerpt": body[:1500]},
                )
            is_busy = any(b in low for b in ("đang kiểm tra", "đang tải lên", "đang đọc tệp", "đang xử lý"))
            if not is_busy:
                cand_commit = self._find_by_type(
                    "Button",
                    ["Tiếp tục kết chuyển", "Kết chuyển vào hồ sơ"],
                    timeout_sec=0.3,
                    allow_offscreen=True,
                )
                has_summary = "số dòng còn lỗi phải sửa" in low and "tổng số dòng kiểm tra" in low
                if has_summary or (cand_commit is not None and cand_commit.is_enabled()):
                    # Re-read once after 0.5s so card numbers finish painting
                    time.sleep(0.5)
                    raw_texts = [
                        normalize_text(t.window_text() or "")
                        for t in self._query_type("Text")
                        if (t.window_text() or "").strip()
                    ]
                    body = "\n".join(raw_texts)
                    commit_btn = cand_commit
                    break
                # Guard: if 'Tải lên và kiểm tra' is still sitting idle after 6s, retry physical click once!
                if not val_click_retried and (time.monotonic() - val_click_ts) >= 6.0:
                    still_val = self._find_by_type(
                        "Button",
                        ["Tải lên và kiểm tra", "Kiểm tra tệp"],
                        timeout_sec=0.3,
                        allow_offscreen=True,
                    )
                    if still_val is not None and still_val.is_enabled():
                        val_click_retried = True
                        self.logger.info("[Bước 6] Nút 'Tải lên và kiểm tra' chưa phản hồi -> cuộn và bấm lại...")
                        self._scroll_into_view(still_val)
                        self._click_physical_ctrl(still_val, focus_main=True)
                        time.sleep(2.0)
            time.sleep(1.0)

        # Parse exact live v1.2.39 summary cards:
        #   '<N>' followed by 'Tổng số dòng kiểm tra'
        #   '<E>' followed by 'Số dòng còn lỗi phải sửa'
        #   '<V>' followed by 'Số dòng hợp lệ'
        def _card_int(label_kw: str) -> Optional[int]:
            kw_low = label_kw.lower()
            for idx, txt in enumerate(raw_texts):
                if kw_low in txt.lower() and idx > 0:
                    prev = raw_texts[idx - 1].replace(".", "").replace(",", "").strip()
                    if prev.isdigit():
                        return int(prev)
            return None

        total_rows = _card_int("Tổng số dòng kiểm tra")
        err_rows = _card_int("Số dòng còn lỗi phải sửa")
        valid_rows = _card_int("Số dòng hợp lệ")

        self.logger.info(
            f"[Bước 6] Kết quả kiểm tra Excel: Tổng={total_rows}, Lỗi phải sửa={err_rows}, Hợp lệ={valid_rows}."
        )

        # Strict check: NEVER skip error rows, NEVER modify Excel!
        if err_rows is not None and err_rows > 0:
            err_lines = [
                ln for ln in raw_texts
                if re.search(r"(?:lỗi|dòng\s*\d+|sheet|cột\s*[A-Z]|[A-Z]\d+)", ln, re.IGNORECASE)
                and not any(ok in ln.lower() for ok in ["0 lỗi", "không có lỗi", "lỗi và giải trình", "lỗi đến từng ô"])
            ]
            raise AutomationError(
                f"File Excel '{unit.excel_meta.file_name}' có {err_rows} dòng còn lỗi phải sửa (Tổng {total_rows}, Hợp lệ {valid_rows}). Dừng toàn bộ!",
                step=step,
                detail={
                    "excel_file": unit.excel_meta.file_name,
                    "unit_code": unit.unit_code,
                    "total_rows": total_rows,
                    "error_rows": err_rows,
                    "valid_rows": valid_rows,
                    "error_lines": err_lines[:120],
                    "screen_excerpt": body[:2000],
                },
            )
        if total_rows is not None and valid_rows is not None and (total_rows == 0 or valid_rows < total_rows):
            raise AutomationError(
                f"File Excel '{unit.excel_meta.file_name}' không đủ 100% dòng hợp lệ (Tổng={total_rows}, Hợp lệ={valid_rows}). Dừng toàn bộ!",
                step=step,
                detail={"total_rows": total_rows, "valid_rows": valid_rows, "error_rows": err_rows},
            )

        if commit_btn is None:
            commit_btn = self._find_by_type(
                "Button",
                ["Tiếp tục kết chuyển", "Kết chuyển vào hồ sơ", "Kết chuyển"],
                timeout_sec=10.0,
                allow_offscreen=True,
            )
        if commit_btn is None or not commit_btn.is_enabled():
            raise AutomationError(f"Nút 'Tiếp tục kết chuyển' không khả dụng cho '{unit.excel_meta.file_name}'.", step=step)

        self.logger.info(f"[Bước 6] File Excel đạt 100% ({valid_rows}/{total_rows} dòng, 0 lỗi) -> bấm '{commit_btn.window_text()}'...")
        self._invoke_button(commit_btn, focus_main=True)
        time.sleep(2.5)

        # Wizard Step 3 ('Tiếp tục kết chuyển') advances to Step 4 ('Kết chuyển vào hồ sơ') —
        # Note: on 1080p / 1366x768 screens 'Kết chuyển vào hồ sơ' sits below the fold (vis=False, en=True), so use allow_offscreen=True!
        final_commit_btn = self._find_modal_button(
            ["Kết chuyển vào hồ sơ", "Bắt đầu kết chuyển", "Xác nhận kết chuyển", "Kết chuyển dữ liệu", "Kết chuyển", "Xác nhận", "Đồng ý"],
            exclude_ctrl=commit_btn,
            exclude_exact=["Tiếp tục kết chuyển", "Hủy", "Quay lại", "Nạp lại tệp đã sửa"],
            timeout_sec=8.0,
            allow_offscreen=True,
        )
        # Guard: if Step 3 'Tiếp tục kết chuyển' didn't advance on first click, scroll & click physically once more
        if final_commit_btn is None:
            still_step3 = self._find_by_type(
                "Button", ["Tiếp tục kết chuyển"], exact=True, timeout_sec=0.4, allow_offscreen=True
            )
            if still_step3 is not None and still_step3.is_enabled():
                self.logger.info("[Bước 6] Nút 'Tiếp tục kết chuyển' chưa sang bước 4 -> cuộn và bấm lại...")
                self._scroll_into_view(still_step3)
                self._click_physical_ctrl(still_step3, focus_main=True)
                time.sleep(2.5)
                final_commit_btn = self._find_modal_button(
                    ["Kết chuyển vào hồ sơ", "Bắt đầu kết chuyển", "Xác nhận kết chuyển", "Kết chuyển dữ liệu", "Kết chuyển", "Xác nhận", "Đồng ý"],
                    exclude_ctrl=still_step3,
                    exclude_exact=["Tiếp tục kết chuyển", "Hủy", "Quay lại", "Nạp lại tệp đã sửa"],
                    timeout_sec=10.0,
                    allow_offscreen=True,
                )
        if final_commit_btn is not None:
            self.logger.info(f"[Bước 6] Xác nhận bước 4 kết chuyển -> bấm '{final_commit_btn.window_text()}'...")
            self._invoke_button(final_commit_btn, focus_main=True)
            time.sleep(2.5)
            # In case clicking Step 4 'Kết chuyển vào hồ sơ' also opens a confirmation modal
            confirm2 = self._find_modal_button(
                ["Kết chuyển vào hồ sơ", "Xác nhận kết chuyển", "Xác nhận", "Đồng ý", "Kết chuyển"],
                exclude_ctrl=final_commit_btn,
                exclude_exact=["Tiếp tục kết chuyển", "Hủy", "Quay lại", "Nạp lại tệp đã sửa"],
                timeout_sec=5.0,
                allow_offscreen=True,
            )
            if confirm2 is not None:
                self._invoke_button(confirm2, focus_main=True)
                time.sleep(2.0)

        deadline = time.monotonic() + self.config.import_timeout_sec
        committed = False
        while time.monotonic() < deadline:
            time.sleep(1.0)
            low = self._collect_texts().lower()
            if any(b in low for b in ("đang kết chuyển", "đang xử lý", "đang ghi dữ liệu")):
                continue
            if any(
                k in low
                for k in [
                    "kết chuyển thành công",
                    "đã kết chuyển",
                    "hoàn tất kết chuyển",
                    "nhập dữ liệu thành công",
                    "đã ghi vào hồ sơ",
                    "mở nhập 09 biểu",
                    "đi tới kiểm tra",
                ]
            ):
                committed = True
                break
            if "thất bại" in low:
                raise AutomationError("Kết chuyển dữ liệu Excel vào hồ sơ báo thất bại.", step=step)

        if not committed:
            raise AutomationError("Không nhận được xác nhận kết chuyển dữ liệu Excel thành công.", step=step)

        self.logger.info(f"[Bước 6] Đã nhập và kết chuyển file '{unit.excel_meta.file_name}' thành công.")
        return {"status_import": f"Đã kết chuyển ({unit.excel_meta.file_name})"}

    # ------------------------------------------------------------------
    # STEP 7: Verify imported data (D2 -> Kiểm tra toàn bộ -> Kiểm tra và gửi)
    # ------------------------------------------------------------------
    def step7_verify_data_and_readiness(self, unit: UnitInput) -> None:
        step = WorkflowStep.STEP_7_DESKTOP_VERIFY.value
        self.verify_logged_in_unit_context(unit, step)
        self.logger.info("[Bước 7] Mở 'Nhập 09 biểu' -> kiểm tra tab D2 và toàn bộ dữ liệu...")
        self._navigate_sidebar("Nhập 09 biểu", step)

        self._select_form_tab(["D2"], "D2", step, optional=False)
        time.sleep(1.5)
        self._wait_idle(25)

        d2_cnt = self._get_grid_row_count()
        if d2_cnt <= 0:
            raise AutomationError("Sau khi kết chuyển Excel nhưng biểu D2 không có dòng dữ liệu nào!", step=step)

        check_all = self._find_by_type("Button", ["Kiểm tra toàn bộ dữ liệu", "Kiểm tra lại"], timeout_sec=15.0)
        if check_all is None:
            raise AutomationError("Không tìm thấy nút 'Kiểm tra toàn bộ dữ liệu' tại tab D2.", step=step)
        self._click(check_all)
        time.sleep(3.5)
        self._wait_idle(self.config.action_timeout_sec)

        d2_txt = normalize_text(self._collect_texts())
        if re.search(r"lỗi phải sửa\s*[:：]?\s*[1-9]|([1-9]\d*)\s*lỗi\s*(?:phải sửa|chặn)", d2_txt, re.IGNORECASE):
            raise AutomationError(
                "Kiểm tra toàn bộ dữ liệu tại D2 phát hiện lỗi chặn. Dừng toàn bộ!",
                step=step,
                detail={"screen_excerpt": d2_txt[:1500]},
            )

        self._navigate_sidebar("Kiểm tra và gửi", step)
        self._wait_idle(self.config.action_timeout_sec)

        # Wait patiently up to 15s for 'Kiểm tra và gửi' readiness verdict to finish computing
        verdict_deadline = time.monotonic() + 15.0
        send_txt = ""
        send_low = ""
        while time.monotonic() < verdict_deadline:
            send_txt = normalize_text(self._collect_texts())
            send_low = send_txt.lower()
            if any(
                re.search(pat, send_low)
                for pat in (r"([1-9]\d*)\s*lỗi\s*(?:phải sửa|chặn)", r"chưa đủ điều kiện", r"không đủ điều kiện", r"còn lỗi chặn")
            ):
                raise AutomationError(
                    "Menu 'Kiểm tra và gửi' báo hồ sơ CHƯA đủ điều kiện gửi (còn lỗi chặn). Dừng toàn bộ!",
                    step=step,
                    detail={"screen_excerpt": send_txt[:1500]},
                )
            if any(ok in send_low for ok in ("không còn lỗi phải sửa", "đủ điều kiện", "đủ các biểu bắt buộc")):
                break
            time.sleep(0.7)

        if not any(ok in send_low for ok in ["không còn lỗi phải sửa", "đủ điều kiện", "đủ các biểu bắt buộc"]):
            raise AutomationError(
                "Không xác nhận được điều kiện gửi hợp lệ tại menu 'Kiểm tra và gửi'.",
                step=step,
                detail={"screen_excerpt": send_txt[:1500]},
            )

        self.logger.info(f"[Bước 7] Hồ sơ '{unit.unit_code}' đạt kiểm tra D2 ({d2_cnt} dòng) và đủ điều kiện gửi.")

    # ------------------------------------------------------------------
    # STEP 8: Submit profile & record NEW receipt number (GN-...)
    # ------------------------------------------------------------------
    def _extract_latest_receipt(self, text: str) -> Tuple[str, str]:
        m_gn = GN_RECEIPT_REGEX.search(text or "")
        if m_gn:
            code = m_gn.group(0).upper()
            m_ver = VERSION_REGEX.search(code)
            return code, (m_ver.group(0).upper() if m_ver else "")
        m_rc = RECEIPT_REGEX.search(text or "")
        code = m_rc.group(1) if m_rc else ""
        m_ver = VERSION_REGEX.search(code or text or "")
        return code, (m_ver.group(0).upper() if m_ver else "")

    def step8_submit_profile(self, unit: UnitInput) -> Dict[str, Any]:
        step = WorkflowStep.STEP_8_DESKTOP_SUBMIT.value
        self.verify_logged_in_unit_context(unit, step)
        self._navigate_sidebar("Giao nộp hồ sơ", step)
        self._wait_idle(20)

        # Record any PREVIOUS receipt code before clicking submit so we ONLY confirm a NEW submission!
        pre_txt = normalize_text(self._collect_texts())
        prev_receipt, _ = self._extract_latest_receipt(pre_txt)

        submit_btn = self._find_by_type(
            "Button",
            ["Giao nộp hồ sơ kê khai", "Giao nộp hồ sơ"],
            timeout_sec=10.0,
            allow_offscreen=True,
        )
        # Handle half-done / manual Step 8: if submit button is disabled/absent AND page already shows
        # a submitted receipt (GN-...) in 'Chờ phê duyệt' / 'Đang kiểm chứng' / 'Đã nhận' state -> accept cleanly!
        pre_low = pre_txt.lower()
        already_submitted_markers = (
            "đang chờ phê duyệt",
            "chờ phê duyệt",
            "đang kiểm chứng",
            "đã nhận, đang kiểm tra",
            "đã gửi lên cấp trên",
            "đã giao nộp hồ sơ",
        )
        if (submit_btn is None or not submit_btn.is_enabled()) and prev_receipt and any(
            m in pre_low for m in already_submitted_markers
        ):
            _, prev_ver = self._extract_latest_receipt(pre_txt)
            self.logger.info(
                f"[Bước 8] Hồ sơ '{unit.unit_code}' đã được giao nộp từ trước (Mã tra cứu='{prev_receipt}', Phiên bản='{prev_ver}') -> coi Bước 8 hoàn tất."
            )
            return {
                "receipt_number": prev_receipt,
                "profile_version": prev_ver,
                "status_submit": f"Đã giao nộp từ trước ({prev_receipt})",
            }

        if submit_btn is None:
            raise AutomationError("Không tìm thấy nút 'Giao nộp hồ sơ kê khai'.", step=step)
        if not submit_btn.is_enabled():
            raise AutomationError("Nút 'Giao nộp hồ sơ kê khai' đang bị khóa (chưa đủ điều kiện giao nộp).", step=step)

        def _trigger_submit_click(btn_ctrl: UIAWrapper, attempt_no: int, max_attempts: int) -> None:
            self.logger.info(
                f"[Bước 8] Bấm 'Giao nộp hồ sơ kê khai' (lần {attempt_no}/{max_attempts}) cho '{unit.unit_code}'..."
            )
            self._scroll_into_view(btn_ctrl)
            self._click(btn_ctrl)
            time.sleep(2.2)
            confirm_btn = self._find_modal_button(
                ["Xác nhận giao nộp", "Giao nộp hồ sơ", "Giao nộp", "Xác nhận", "Đồng ý"],
                exclude_ctrl=btn_ctrl,
                timeout_sec=8.0,
            )
            if confirm_btn is not None:
                self._invoke_button(confirm_btn, focus_main=True)
                time.sleep(2.0)
                still_modal = self._find_modal_button(
                    ["Xác nhận giao nộp", "Giao nộp hồ sơ", "Giao nộp", "Xác nhận", "Đồng ý"],
                    exclude_ctrl=btn_ctrl,
                    timeout_sec=1.0,
                )
                if still_modal is not None:
                    self._click_physical_ctrl(still_modal, focus_main=True)
                    time.sleep(1.5)

        max_submit_attempts = 3
        submit_attempt = 1
        _trigger_submit_click(submit_btn, submit_attempt, max_submit_attempts)

        deadline = time.monotonic() + self.config.sync_timeout_sec
        new_receipt = ""
        new_ver = ""
        succeeded = False
        idle_since: Optional[float] = None
        last_txt = ""

        ok_banners = (
            "giao nộp dữ liệu kê khai thành công",
            "giao nộp thành công",
            "vừa được chuyển sang đang kiểm chứng",
            "vừa được chuyển sang đã gửi cấp trên",
            "vừa được chuyển sang chờ phê duyệt",
        )
        busy_markers = (
            "không bấm lại",
            "mất vài chục phút",
            "đang giao nộp",
            "đang gửi hồ sơ",
            "đang xử lý giao nộp",
        )
        retryable_submit_errors = (
            "máy chủ chưa nạp được",
            "thất bại",
        )

        while time.monotonic() < deadline:
            time.sleep(0.8)
            txt = normalize_text(self._collect_texts())
            last_txt = txt
            low = txt.lower()
            for net_err in ["lỗi mạng", "mất kết nối", "failed to fetch"]:
                if net_err in low:
                    raise NetworkError(f"Lỗi mạng khi giao nộp hồ sơ ('{net_err}').", step=step)

            cur_receipt, cur_ver = self._extract_latest_receipt(txt)
            is_new_receipt = bool(cur_receipt) and (cur_receipt != prev_receipt)
            is_ok_banner = any(ok in low for ok in ok_banners)

            if is_new_receipt:
                new_receipt = cur_receipt
                new_ver = cur_ver
                succeeded = True
                break

            if is_ok_banner:
                # Toast appeared (e.g. 'Hồ sơ vừa được chuyển sang Đã gửi cấp trên') before Lịch sử refreshed:
                # wait up to 12s to capture the new GN-... receipt & V-version cleanly!
                settle_end = time.monotonic() + 12.0
                while time.monotonic() < settle_end:
                    time.sleep(0.8)
                    t2 = normalize_text(self._collect_texts())
                    r2, v2 = self._extract_latest_receipt(t2)
                    if r2 and r2 != prev_receipt:
                        cur_receipt, cur_ver = r2, v2
                        break
                new_receipt = cur_receipt if cur_receipt != prev_receipt else ""
                new_ver = cur_ver if cur_receipt != prev_receipt else ""
                succeeded = True
                break

            # Check whether Desktop App is actively submitting (spinner / disabled button / 'không bấm lại')
            cur_btn = self._find_by_type(
                "Button",
                ["Giao nộp hồ sơ kê khai", "Giao nộp hồ sơ"],
                timeout_sec=0.2,
                allow_offscreen=True,
            )
            is_busy = any(m in low for m in busy_markers) or (cur_btn is not None and not cur_btn.is_enabled())
            if is_busy:
                idle_since = None
                continue

            # Button returned to idle/enabled WITHOUT a new receipt (intermittent v1.2.39 glitch where
            # 1st click fails with 'Máy chủ chưa nạp được...' and a 2nd click succeeds cleanly!)
            if cur_btn is not None and cur_btn.is_enabled():
                now_m = time.monotonic()
                if idle_since is None:
                    idle_since = now_m
                    continue
                has_err_banner = any(e in low for e in retryable_submit_errors)
                idle_threshold = 3.0 if has_err_banner else 6.0
                if (now_m - idle_since) >= idle_threshold:
                    if submit_attempt < max_submit_attempts:
                        submit_attempt += 1
                        self.logger.warning(
                            f"[Bước 8] Lần bấm Giao nộp {submit_attempt - 1} chưa ra biên nhận mới "
                            f"(nút 'Giao nộp hồ sơ kê khai' đã bật lại) -> tự động bấm Giao nộp lại "
                            f"lần {submit_attempt}/{max_submit_attempts}..."
                        )
                        _trigger_submit_click(cur_btn, submit_attempt, max_submit_attempts)
                        idle_since = None
                        deadline = max(deadline, time.monotonic() + self.config.sync_timeout_sec)
                        continue
                    # Exhausted all 3 submit clicks and still back at idle with error/no receipt -> fail fast cleanly!
                    if has_err_banner or (now_m - idle_since) >= 12.0:
                        raise AutomationError(
                            f"Đã bấm 'Giao nộp hồ sơ kê khai' {max_submit_attempts}/{max_submit_attempts} lần "
                            f"nhưng phần mềm vẫn không xác nhận giao nộp thành công (mã trước đó: '{prev_receipt}').",
                            step=step,
                            detail={"screen_excerpt": txt[:1200]},
                        )

        if not succeeded:
            raise AutomationError(
                f"Không xác nhận được mã biên nhận/tra cứu mới sau khi giao nộp (mã trước đó: '{prev_receipt}').",
                step=step,
                detail={"screen_excerpt": last_txt[:1200]},
            )

        self.logger.info(
            f"[Bước 8] Đã giao nộp hồ sơ '{unit.unit_code}' thành công. Mã tra cứu='{new_receipt}', Phiên bản='{new_ver}'."
        )
        return {
            "receipt_number": new_receipt or "(Đã giao nộp)",
            "profile_version": new_ver,
            "status_submit": f"Giao nộp thành công ({new_receipt})" if new_receipt else "Giao nộp thành công",
        }

    def inspect_diagnostics(self) -> Dict[str, Any]:
        win = self.ensure_app_connected()
        btns = self._query_type("Button")
        links = self._query_type("Hyperlink")
        return {
            "window_title": win.window_text(),
            "class_name": win.class_name(),
            "uia_controls_count": len(btns) + len(links),
            "is_login_screen": self._is_on_login_screen(),
        }

    # ------------------------------------------------------------------
    # MODE 1 / PHASE 2B: Change kekhai (Data-Entry) password on Desktop App
    # Uses live-verified AutomationIds (vtvl-u, vtvl-p, vtvl-cur, vtvl-new, vtvl-re)
    # and ALWAYS logs out immediately after password change succeeds!
    # ------------------------------------------------------------------
    _INITIAL_FCP_PROMPTS = (
        "đồng chí cần đặt mật khẩu mới trước khi bắt đầu",
        "đặt mật khẩu mới trước khi bắt đầu",
    )
    _ALERT_CLASS_TOKENS = (
        "ant-alert-error",
        "ant-alert-warning",
        "ant-alert",
        "ant-message-error",
        "ant-form-item-explain-error",
    )

    def _detect_auth_screen(self) -> DesktopAuthScreen:
        """Classify Desktop App screen cleanly during password-change automation.
        Strict priority avoids misclassifying Dashboard pages that contain 2+ Edit controls as LOGIN!
        """
        self.ensure_app_connected()
        # 1. Force-change-password overlay (exact AutomationIds, highest priority)
        if (
            self._find_by_automation_id("vtvl-cur", "Edit") is not None
            or self._find_by_automation_id("vtvl-new", "Edit") is not None
            or self._find_by_automation_id("vtvl-re", "Edit") is not None
        ):
            return DesktopAuthScreen.FORCE_CHANGE_PASSWORD

        # 2. Exact Login form inputs (exact AutomationIds vtvl-u & vtvl-p ONLY — no fallback before Dashboard!)
        u_exact = self._find_by_automation_id("vtvl-u", "Edit")
        p_exact = self._find_by_automation_id("vtvl-p", "Edit")
        if u_exact is not None and p_exact is not None:
            return DesktopAuthScreen.LOGIN

        # 3. Dashboard (account chip, sidebar, or 'Vào làm việc')
        if (
            self._find_by_type("Button", ["Tài khoản"], exact=True, timeout_sec=0.1) is not None
            or self._find_by_type("Hyperlink", ["Nhập 09 biểu"], exact=True, timeout_sec=0.1) is not None
            or self._find_by_type("Button", ["Vào làm việc"], exact=True, timeout_sec=0.1) is not None
        ):
            return DesktopAuthScreen.DASHBOARD

        # 4. Locked screen or logged-out splash / fallback Login form
        txt_low = self._collect_texts().lower()
        if "màn khóa" in txt_low or "mở khóa" in txt_low:
            return DesktopAuthScreen.LOCKED
        if "đã đăng xuất" in txt_low or self._find_by_type("Button", ["Đăng nhập lại"], exact=True, timeout_sec=0.1) is not None:
            return DesktopAuthScreen.LOGIN
        u_fb, p_fb = self._get_login_edits(allow_fallback=True)
        if u_fb is not None and p_fb is not None:
            return DesktopAuthScreen.LOGIN
        return DesktopAuthScreen.UNKNOWN

    def _read_auth_alert_text(self, ignore_initial_prompt: bool = False) -> str:
        """Read visible Ant Design error/alert messages inside the Desktop WebView2 document."""
        messages: List[str] = []
        try:
            doc = self._get_doc(timeout_sec=2.0)
            for ct in ("Group", "Text"):
                for el in doc.descendants(control_type=ct):
                    try:
                        cls = (getattr(el.element_info, "class_name", "") or "").casefold()
                        if not any(tok in cls for tok in self._ALERT_CLASS_TOKENS):
                            continue
                        if not el.is_visible():
                            continue
                        rect = el.rectangle()
                        if rect.width() <= 0 or rect.height() <= 0:
                            continue
                        raw = (el.window_text() or "").strip()
                        if not raw:
                            parts = []
                            for t in el.descendants(control_type="Text"):
                                tv = (t.window_text() or "").strip()
                                if tv and tv not in parts:
                                    parts.append(tv)
                            raw = " ".join(parts).strip()
                        if not raw:
                            continue
                        norm = normalize_text(raw).casefold().rstrip(".!?")
                        if ignore_initial_prompt and any(p in norm for p in self._INITIAL_FCP_PROMPTS):
                            continue
                        if raw not in messages:
                            messages.append(raw)
                    except Exception:
                        continue
        except Exception:
            pass
        if messages:
            return " | ".join(messages)

        # Fallback keyword scan on visible text nodes (for login / server error banners)
        txt = self._collect_texts()
        for line in txt.splitlines():
            low = normalize_text(line).casefold().rstrip(".!?")
            if not low:
                continue
            if ignore_initial_prompt and any(p in low for p in self._INITIAL_FCP_PROMPTS):
                continue
            if any(
                kw in low
                for kw in (
                    "trùng 5 mật khẩu",
                    "5 mật khẩu gần nhất",
                    "mật khẩu hiện tại không đúng",
                    "mật khẩu cũ không đúng",
                    "sai mật khẩu",
                    "không đúng",
                    "tạm khóa",
                    "khóa tạm",
                    "bị khóa",
                    "không tồn tại",
                    "mất kết nối",
                    "network error",
                    "failed to fetch",
                )
            ):
                return line.strip()
        return ""

    def _restart_app_to_login(self) -> bool:
        """Restart vtvl-desktop.exe cleanly when stuck on Force-Change-Password or Locked (no Cancel/Logout button)."""
        exe_name = Path(self.config.desktop_exe_path).name
        self.logger.info("[Đổi MK App] Khởi động lại %s để về màn Đăng nhập sạch...", exe_name)
        try:
            subprocess.run(
                ["taskkill", "/IM", exe_name, "/T", "/F"],
                capture_output=True,
                text=True,
                timeout=10,
                check=False,
            )
        except Exception as exc:
            self.logger.warning("[Đổi MK App] Lỗi đóng tiến trình cũ: %s", exc)
        self._win = None
        self._current_user = None
        self._current_password = None
        time.sleep(1.2)

        try:
            self.ensure_app_connected()
        except Exception as exc:
            self.logger.error("[Đổi MK App] Không khởi động lại được Desktop App: %s", exc)
            return False

        deadline = time.monotonic() + 25.0
        while time.monotonic() < deadline:
            sc = self._detect_auth_screen()
            if sc == DesktopAuthScreen.LOGIN:
                self._click_relogin_splash_if_needed()
                u_e, p_e = self._get_login_edits()
                if u_e is not None and p_e is not None:
                    return True
            elif sc == DesktopAuthScreen.DASHBOARD:
                try:
                    self._logout_in_app()
                    self._click_relogin_splash_if_needed()
                    return True
                except Exception:
                    pass
            time.sleep(0.5)
        return False

    def _click_relogin_splash_if_needed(self) -> None:
        if self._find_by_automation_id("vtvl-cur", "Edit") is not None:
            return
        cur_txt = self._collect_texts().lower()
        has_banner = "đã đăng xuất" in cur_txt
        has_login_btn = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=0.3) is not None
        if has_banner or not has_login_btn:
            relogin = self._find_by_type("Button", ["Đăng nhập lại"], exact=True, timeout_sec=1.0)
            if relogin is not None:
                self._click(relogin)
                time.sleep(1.5)
                if "đã đăng xuất" in self._collect_texts().lower():
                    self._click_physical_ctrl(relogin, focus_main=True)
                    time.sleep(1.5)

    def _safe_logout_after_auth(self, username: str) -> None:
        """Immediately logout right after Desktop App enters Dashboard following login / password change."""
        try:
            self._logout_in_app()
            self._click_relogin_splash_if_needed()
            self.logger.info("[Đổi MK App] Đã đăng xuất sạch sau khi hoàn tất '%s'.", username)
        except Exception as exc:
            self.logger.warning("[Đổi MK App] Đăng xuất sau '%s' gặp trở ngại (%s) -> khởi động lại app sạch.", username, exc)
            self._restart_app_to_login()

    def _ensure_clean_login_for_pwd_change(self) -> None:
        self.ensure_app_connected()
        sc = self._detect_auth_screen()
        if sc == DesktopAuthScreen.DASHBOARD:
            self._safe_logout_after_auth("phiên trước")
            sc = self._detect_auth_screen()
        elif sc == DesktopAuthScreen.LOGIN:
            self._click_relogin_splash_if_needed()
        if sc in (DesktopAuthScreen.FORCE_CHANGE_PASSWORD, DesktopAuthScreen.LOCKED, DesktopAuthScreen.UNKNOWN):
            self._restart_app_to_login()
        u_e, p_e = self._get_login_edits()
        if u_e is None or p_e is None:
            self._restart_app_to_login()
            u_e, p_e = self._get_login_edits()
        if u_e is None or p_e is None:
            raise RuntimeError("Không thể đưa Desktop App về màn hình Đăng nhập (thiếu vtvl-u / vtvl-p).")

    def _submit_desktop_login_once(self, username: str, password: str) -> Tuple[DesktopAuthScreen, str]:
        self._ensure_clean_login_for_pwd_change()
        login_btn = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=6.0)
        if login_btn is None:
            raise RuntimeError("Không tìm thấy nút 'Đăng nhập' trên Desktop App.")

        prev_alert = self._read_auth_alert_text(ignore_initial_prompt=False)
        both_ok = False
        for _ in range(3):
            u_edit, p_edit = self._get_login_edits()
            if u_edit is None or p_edit is None:
                time.sleep(0.4)
                continue
            u_ok = self._paste_into_edit(u_edit, username, is_password=False)
            p_ok = self._paste_into_edit(p_edit, password, is_password=True)
            time.sleep(0.25)
            if (
                u_ok
                and p_ok
                and self._edit_matches(self._read_edit_value(u_edit), username, False)
                and self._edit_matches(self._read_edit_value(p_edit), password, True)
            ):
                both_ok = True
                break
            time.sleep(0.3)

        u_edit, p_edit = self._get_login_edits()
        if (
            not both_ok
            or u_edit is None
            or p_edit is None
            or not self._edit_matches(self._read_edit_value(u_edit), username, False)
            or not self._edit_matches(self._read_edit_value(p_edit), password, True)
        ):
            return DesktopAuthScreen.LOGIN, "Không điền đủ TK/MK vào ô đăng nhập Desktop App (đã hủy bấm Đăng nhập)."

        login_btn = self._find_by_type("Button", ["Đăng nhập"], exact=True, timeout_sec=5.0)
        if login_btn is None or not login_btn.is_enabled():
            return DesktopAuthScreen.LOGIN, "Nút 'Đăng nhập' trên Desktop App không khả dụng sau khi điền TK/MK."

        self._click(login_btn)
        start = time.monotonic()
        deadline = start + max(25.0, float(self.config.action_timeout_sec))
        while time.monotonic() < deadline:
            time.sleep(0.4)
            sc = self._detect_auth_screen()
            if sc in (DesktopAuthScreen.FORCE_CHANGE_PASSWORD, DesktopAuthScreen.DASHBOARD):
                return sc, ""
            cur_alert = self._read_auth_alert_text(ignore_initial_prompt=False)
            elapsed = time.monotonic() - start
            if cur_alert and (cur_alert != prev_alert or elapsed >= 2.5):
                return DesktopAuthScreen.LOGIN, cur_alert

        return DesktopAuthScreen.LOGIN, "Timeout chờ phản hồi đăng nhập Desktop App."

    def _submit_desktop_new_password_once(self, current_password: str, new_password: str) -> Tuple[bool, DesktopAuthScreen, str]:
        if self._detect_auth_screen() != DesktopAuthScreen.FORCE_CHANGE_PASSWORD:
            return False, self._detect_auth_screen(), "Desktop App không ở màn Bắt buộc đổi mật khẩu."

        cur_input = self._find_by_automation_id("vtvl-cur", "Edit")
        new_input = self._find_by_automation_id("vtvl-new", "Edit")
        re_input = self._find_by_automation_id("vtvl-re", "Edit")
        save_btn = self._find_by_type("Button", ["Lưu mật khẩu mới"], exact=True, timeout_sec=6.0)
        if not all((cur_input, new_input, re_input, save_btn)):
            return False, DesktopAuthScreen.FORCE_CHANGE_PASSWORD, "Không tìm đủ ô vtvl-cur / vtvl-new / vtvl-re / nút Lưu mật khẩu mới."

        prev_alert = self._read_auth_alert_text(ignore_initial_prompt=True)
        all_three_ok = False
        for _ in range(3):
            c_ok = self._paste_into_edit(cur_input, current_password, is_password=True)
            n_ok = self._paste_into_edit(new_input, new_password, is_password=True)
            r_ok = self._paste_into_edit(re_input, new_password, is_password=True)
            time.sleep(0.25)
            if (
                c_ok
                and n_ok
                and r_ok
                and self._edit_matches(self._read_edit_value(cur_input), current_password, True)
                and self._edit_matches(self._read_edit_value(new_input), new_password, True)
                and self._edit_matches(self._read_edit_value(re_input), new_password, True)
            ):
                all_three_ok = True
                break
            time.sleep(0.3)

        if not all_three_ok:
            return (
                False,
                DesktopAuthScreen.FORCE_CHANGE_PASSWORD,
                "Không điền khớp đủ 3 ô mật khẩu (hiện tại / mới / nhập lại) trên Desktop App — đã hủy bấm Lưu!",
            )

        # Wait up to 6s for 'Lưu mật khẩu mới' to become enabled
        en_deadline = time.monotonic() + 6.0
        while not save_btn.is_enabled() and time.monotonic() < en_deadline:
            time.sleep(0.25)
        if not save_btn.is_enabled():
            err_now = self._read_auth_alert_text(ignore_initial_prompt=True)
            return False, DesktopAuthScreen.FORCE_CHANGE_PASSWORD, err_now or "Nút 'Lưu mật khẩu mới' vẫn bị khóa (MK chưa đạt quy tắc)."

        self._click(save_btn)
        start = time.monotonic()
        deadline = start + max(25.0, float(self.config.action_timeout_sec))
        while time.monotonic() < deadline:
            time.sleep(0.4)
            sc = self._detect_auth_screen()
            if sc == DesktopAuthScreen.DASHBOARD:
                return True, DesktopAuthScreen.DASHBOARD, ""
            cur_alert = self._read_auth_alert_text(ignore_initial_prompt=True)
            elapsed = time.monotonic() - start
            if cur_alert and (cur_alert != prev_alert or elapsed >= 2.5):
                return False, DesktopAuthScreen.FORCE_CHANGE_PASSWORD, cur_alert

        return False, self._detect_auth_screen(), "Timeout chờ phản hồi sau khi bấm 'Lưu mật khẩu mới'."

    def change_kekhai_password_flow(
        self,
        account: PasswordChangeAccount,
        strategy: PasswordStrategy,
        masker: Optional[SecretMaskingFilter] = None,
        dry_run: bool = False,
    ) -> PasswordChangeResult:
        """Complete state machine for changing ONE kekhai account's password on Desktop App.

        - Logs in (current -> optional fallback target on credential error only).
        - If Dashboard reached directly (no force change) -> logs out immediately, returns SKIPPED_NO_FORCE_CHANGE.
        - If Force-Change-Password reached -> tries suffixes ['', '!', '&', '$', '#'] ONLY on 5-password reuse error.
        - Immediately logs out upon reaching Dashboard after saving new password (just like live VTVL Desktop App behavior!).
        """
        sec = masker or get_secret_masker()
        sec.register_secrets([account.current_password, account.target_new_password])
        try:
            candidates = strategy.generate_candidates(account.target_new_password)
        except ValueError as exc:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="kekhai",
                status=AccountProcessStatus.CHANGE_FAILED,
                error_note=str(exc),
                timestamp=now_vn_timestamp(),
            )
        sec.register_secrets(candidates)

        if not account.current_password:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="kekhai",
                status=AccountProcessStatus.LOGIN_FAILED,
                error_note="Thiếu MK đơn vị hiện tại (chưa lấy MK tạm hoặc cột trống).",
                timestamp=now_vn_timestamp(),
            )

        if dry_run:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="kekhai",
                status=AccountProcessStatus.DRY_RUN,
                error_note="[DRY-RUN] Sẽ đổi MK nhập liệu trên Desktop App.",
                timestamp=now_vn_timestamp(),
            )

        login_attempts: List[Tuple[str, str]] = []
        seen_pwds: set[str] = set()
        for pwd, kind in ((account.current_password, "current"), (account.target_new_password, "target")):
            if pwd and pwd not in seen_pwds:
                seen_pwds.add(pwd)
                login_attempts.append((pwd, kind))

        active_pwd = ""
        logged_kind = ""
        login_tries = 0
        for idx, (pwd, kind) in enumerate(login_attempts, start=1):
            login_tries = idx
            try:
                sc, err = self._submit_desktop_login_once(account.username, pwd)
            except Exception as exc:
                self._restart_app_to_login()
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="kekhai",
                    status=AccountProcessStatus.ERROR,
                    error_note=sec.mask_text(f"Lỗi ngoại lệ khi đăng nhập App: {exc}"),
                    timestamp=now_vn_timestamp(),
                    attempts=login_tries,
                )

            if sc == DesktopAuthScreen.DASHBOARD:
                # App logged straight into Dashboard -> logout immediately for next account!
                self._safe_logout_after_auth(account.username)
                note = (
                    "Đăng nhập App bằng MK đơn vị thành công (không bắt đổi MK)."
                    if kind == "current"
                    else "MK tạm sai; đăng nhập App thành công bằng MK mới (không bắt đổi MK)."
                )
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="kekhai",
                    status=AccountProcessStatus.SKIPPED_NO_FORCE_CHANGE,
                    applied_password=pwd,
                    error_note=note,
                    timestamp=now_vn_timestamp(),
                    attempts=login_tries,
                )

            if sc == DesktopAuthScreen.FORCE_CHANGE_PASSWORD:
                active_pwd = pwd
                logged_kind = kind
                break

            last_err = err or "Sai tên đăng nhập hoặc mật khẩu trên Desktop App."
            if is_non_credential_login_error(last_err):
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="kekhai",
                    status=AccountProcessStatus.LOGIN_FAILED,
                    error_note=sec.mask_text(last_err),
                    timestamp=now_vn_timestamp(),
                    attempts=login_tries,
                )

            if idx < len(login_attempts):
                self.logger.info("[%s] Đăng nhập App bằng MK tạm thất bại -> thử fallback bằng MK mục tiêu.", account.username)
                continue

            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="kekhai",
                status=AccountProcessStatus.LOGIN_FAILED,
                error_note=sec.mask_text(last_err),
                timestamp=now_vn_timestamp(),
                attempts=login_tries,
            )

        change_candidates: List[Tuple[str, str]] = []
        for i, cand in enumerate(candidates):
            if cand == active_pwd:
                continue
            sfx = strategy.suffixes[i] if i < len(strategy.suffixes) else ""
            change_candidates.append((sfx, cand))

        if not change_candidates:
            self._restart_app_to_login()
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="kekhai",
                status=AccountProcessStatus.CHANGE_FAILED,
                error_note="Không còn ứng viên mật khẩu mới khác mật khẩu hiện tại.",
                timestamp=now_vn_timestamp(),
            )

        attempts = 0
        last_err = ""
        exhausted = False
        for idx, (sfx, cand) in enumerate(change_candidates, start=1):
            attempts = idx
            self.logger.info("[Đổi MK App][%s] Thử lưu MK mới lần %d/%d (hậu tố=%r)...", account.username, idx, len(change_candidates), sfx)
            try:
                ok, sc_after, err = self._submit_desktop_new_password_once(active_pwd, cand)
            except Exception as exc:
                self._restart_app_to_login()
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="kekhai",
                    status=AccountProcessStatus.ERROR,
                    error_note=sec.mask_text(f"Lỗi ngoại lệ khi lưu MK mới trên App: {exc}"),
                    timestamp=now_vn_timestamp(),
                    attempts=attempts,
                )

            if ok and sc_after == DesktopAuthScreen.DASHBOARD:
                # App auto-logged into Dashboard right after password change -> logout immediately!
                self._safe_logout_after_auth(account.username)
                note = (
                    f"Đổi MK đơn vị trên App thành công (hậu tố {sfx!r})."
                    if sfx or logged_kind != "current"
                    else "Đổi MK đơn vị trên App thành công."
                )
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="kekhai",
                    status=AccountProcessStatus.SUCCESS,
                    applied_password=cand,
                    error_note=note,
                    timestamp=now_vn_timestamp(),
                    attempts=attempts,
                )

            last_err = err or "Không rõ lỗi khi lưu mật khẩu mới trên Desktop App."
            if strategy.should_retry_next_suffix(last_err):
                if idx < len(change_candidates):
                    self.logger.info("[Đổi MK App][%s] Trùng 5 MK gần nhất -> thử hậu tố tiếp theo.", account.username)
                    continue
                exhausted = True
                break
            self.logger.warning("[Đổi MK App][%s] Lỗi không thuộc diện retry hậu tố -> dừng: %s", account.username, last_err)
            break

        # Stuck on Force-Change-Password (no Cancel/Logout button) -> restart cleanly to Login!
        self._restart_app_to_login()
        return PasswordChangeResult(
            row_index=account.row_index,
            row_indices=list(account.row_indices),
            sheet_name=account.sheet_name,
            username=account.username,
            account_type="kekhai",
            status=AccountProcessStatus.PASSWORD_EXHAUSTED if exhausted else AccountProcessStatus.CHANGE_FAILED,
            error_note=sec.mask_text(
                f"Đã thử hết {attempts} hậu tố mật khẩu nhưng đều trùng 5 MK gần nhất: {last_err}" if exhausted else last_err
            ),
            timestamp=now_vn_timestamp(),
            attempts=attempts,
        )
