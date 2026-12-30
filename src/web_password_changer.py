"""Isolated-incognito Playwright Keycloak password changer — STRICTLY for Secretary (pheduyet) accounts.

Production rules:
  - Per verified VTVL server behavior, Web Keycloak ONLY changes Secretary (pheduyet) accounts;
    Data-entry (kekhai) accounts MUST be changed on Desktop App (vtvl-desktop.exe).
  - Launches a standalone browser (channel='chrome') and creates a brand-new incognito BrowserContext
    per account, closed in `finally` — NEVER touches Admin Chrome Debug (127.0.0.1:9222).
  - Registers all candidate passwords into SecretMaskingFilter BEFORE touching the page or logs.
  - Stops immediately on account lockouts ('tạm khóa', 'khóa tạm') or network errors.
"""
from __future__ import annotations

import logging
from typing import Any, List, Optional, Tuple

from .account_excel_store import now_vn_timestamp
from .account_models import (
    AccountProcessStatus,
    KeycloakScreen,
    PasswordChangeAccount,
    PasswordChangeResult,
)
from .admin_web_driver import find_system_chrome_exe, maximize_playwright_page
from .constants import DEFAULT_WEB_URL
from .logger_setup import SecretMaskingFilter, get_secret_masker
from .password_strategy import PasswordStrategy, is_non_credential_login_error


class WebSecretaryPasswordChanger:
    """Changes Secretary (pheduyet) passwords via isolated incognito Keycloak Web contexts."""

    def __init__(
        self,
        login_url: str = DEFAULT_WEB_URL,
        headless: bool = False,
        logger: Optional[logging.Logger] = None,
        masker: Optional[SecretMaskingFilter] = None,
    ):
        self._login_url = login_url or DEFAULT_WEB_URL
        self._headless = headless
        self._logger = logger or logging.getLogger("vtvl_auto")
        self._masker = masker or get_secret_masker()

        self._page_load_ms = 30000
        self._action_ms = 12000
        self._post_submit_ms = 16000
        self._settle_ms = 700

        self._pw: Any = None
        self._browser: Any = None

    def start(self) -> None:
        if self._browser is not None:
            return
        from playwright.sync_api import sync_playwright

        self._pw = sync_playwright().start()
        chrome_exe = find_system_chrome_exe()
        base_kwargs: dict[str, Any] = {
            "headless": self._headless,
            "args": ["--start-maximized"],
        }
        attempts = [
            ("Google Chrome", {**base_kwargs, "channel": "chrome"}),
        ]
        if chrome_exe is not None:
            attempts.append(("Google Chrome (exe)", {**base_kwargs, "executable_path": str(chrome_exe)}))
        attempts.extend([
            ("Microsoft Edge", {**base_kwargs, "channel": "msedge"}),
            ("Chromium Playwright", dict(base_kwargs)),
        ])
        last_exc: Optional[Exception] = None
        for label, kwargs in attempts:
            try:
                self._browser = self._pw.chromium.launch(**kwargs)
                self._logger.info("[Đổi MK Bí thư] Đã mở trình duyệt ẩn danh cô lập (%s, headless=%s).", label, self._headless)
                return
            except Exception as exc:
                last_exc = exc
                self._logger.warning("[Đổi MK Bí thư] Không mở được %s (%s), thử trình duyệt kế tiếp...", label, exc)
        try:
            self._pw.stop()
        except Exception:
            pass
        self._pw = None
        raise RuntimeError(
            "Không thể khởi động trình duyệt Web (đã thử Google Chrome, Microsoft Edge và Chromium Playwright). "
            f"Vui lòng cài Google Chrome hoặc Microsoft Edge. Chi tiết: {last_exc}"
        ) from last_exc

    def close(self) -> None:
        if self._browser is not None:
            try:
                self._browser.close()
            except Exception:
                pass
            self._browser = None
        if self._pw is not None:
            try:
                self._pw.stop()
            except Exception:
                pass
            self._pw = None

    def _first_visible(self, page: Any, candidates: List[str]) -> Any:
        for sel in candidates:
            try:
                loc = page.locator(sel)
                for i in range(loc.count()):
                    item = loc.nth(i)
                    if item.is_visible():
                        return item
            except Exception:
                continue
        return None

    def _read_error_alert(self, page: Any) -> str:
        for sel in (
            'div.alert[role="alert"]',
            '[role="alert"]',
            ".alert.block",
            ".kc-feedback-text",
            ".alert-error",
            ".ant-alert-message",
        ):
            try:
                loc = page.locator(sel)
                for i in range(loc.count()):
                    item = loc.nth(i)
                    if item.is_visible():
                        txt = " ".join((item.inner_text() or "").split()).strip()
                        if txt:
                            return txt
            except Exception:
                continue
        return ""

    def _detect_screen(self, page: Any) -> KeycloakScreen:
        url = (page.url or "").casefold()
        if any(tok in url for tok in ("required-action", "update_password")):
            return KeycloakScreen.UPDATE_PASSWORD

        new_pwd = self._first_visible(page, ["#password-new", 'input[name="password-new"]'])
        save_btn = self._first_visible(
            page,
            ['button[type="submit"]:has-text("Lưu mật khẩu mới")', 'input[type="submit"]'],
        )
        if new_pwd is not None and save_btn is not None:
            return KeycloakScreen.UPDATE_PASSWORD

        login_form = self._first_visible(page, ["form#kc-form-login", "#username"])
        if any(tok in url for tok in ("/protocol/openid-connect/auth", "/login-actions/authenticate")) or login_form is not None:
            return KeycloakScreen.LOGIN

        if "kekhaivtvl.dcs.vn" in url and "/auth/" not in url:
            return KeycloakScreen.DASHBOARD
        return KeycloakScreen.UNKNOWN

    def _wait_after_submit(self, page: Any, from_screen: KeycloakScreen) -> KeycloakScreen:
        try:
            page.wait_for_load_state("domcontentloaded", timeout=self._post_submit_ms)
        except Exception:
            pass
        elapsed = 0
        step = 250
        while elapsed <= self._post_submit_ms:
            screen = self._detect_screen(page)
            if screen != from_screen:
                page.wait_for_timeout(self._settle_ms)
                return self._detect_screen(page)
            if self._read_error_alert(page):
                return screen
            page.wait_for_timeout(step)
            elapsed += step
        return self._detect_screen(page)

    def _fill_and_submit_login(self, page: Any, username: str, password: str) -> Tuple[KeycloakScreen, str]:
        if self._detect_screen(page) != KeycloakScreen.LOGIN:
            page.goto(self._login_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
            page.wait_for_timeout(self._settle_ms)

        u_loc = self._first_visible(page, ["#username", 'input[name="username"]'])
        p_loc = self._first_visible(page, ["#password", 'input[name="password"]'])
        s_loc = self._first_visible(page, ["button#kc-login", 'input#kc-login', 'button[type="submit"]'])
        if u_loc is None or p_loc is None or s_loc is None:
            return KeycloakScreen.UNKNOWN, "Không tìm thấy ô nhập/nút Đăng nhập trên trang Keycloak."

        verified = False
        for _ in range(3):
            u_loc.fill("", timeout=self._action_ms)
            u_loc.fill(username, timeout=self._action_ms)
            p_loc.fill("", timeout=self._action_ms)
            p_loc.fill(password, timeout=self._action_ms)
            page.wait_for_timeout(200)
            try:
                if u_loc.input_value(timeout=3000) == username and p_loc.input_value(timeout=3000) == password:
                    verified = True
                    break
            except Exception:
                pass
            page.wait_for_timeout(250)
        if not verified:
            return KeycloakScreen.LOGIN, "Không điền khớp đủ TK/MK lên form đăng nhập Keycloak (đã hủy bấm Đăng nhập)."
        s_loc.click(timeout=self._action_ms)

        next_screen = self._wait_after_submit(page, KeycloakScreen.LOGIN)
        err = self._read_error_alert(page) if next_screen == KeycloakScreen.LOGIN else ""
        return next_screen, err

    def _fill_and_submit_new_password(self, page: Any, new_password: str) -> Tuple[KeycloakScreen, str]:
        new_loc = self._first_visible(page, ["#password-new", 'input[name="password-new"]', 'input[type="password"]'])
        cfm_loc = self._first_visible(page, ["#password-confirm", 'input[name="password-confirm"]'])
        if cfm_loc is None:
            pw_inputs = page.locator('input[type="password"]')
            vis = [pw_inputs.nth(i) for i in range(pw_inputs.count()) if pw_inputs.nth(i).is_visible()]
            if len(vis) >= 2:
                new_loc, cfm_loc = vis[0], vis[1]
        btn_loc = self._first_visible(
            page,
            ['button[type="submit"]:has-text("Lưu mật khẩu mới")', 'button[type="submit"]', 'input[type="submit"]'],
        )
        if new_loc is None or cfm_loc is None or btn_loc is None:
            return KeycloakScreen.UNKNOWN, "Không tìm thấy đủ ô Mật khẩu mới / Xác nhận / nút Lưu trên Keycloak."

        verified = False
        for _ in range(3):
            new_loc.fill("", timeout=self._action_ms)
            new_loc.fill(new_password, timeout=self._action_ms)
            cfm_loc.fill("", timeout=self._action_ms)
            cfm_loc.fill(new_password, timeout=self._action_ms)
            page.wait_for_timeout(200)
            try:
                if new_loc.input_value(timeout=3000) == new_password and cfm_loc.input_value(timeout=3000) == new_password:
                    verified = True
                    break
            except Exception:
                pass
            page.wait_for_timeout(250)
        if not verified:
            return KeycloakScreen.UPDATE_PASSWORD, "Không điền khớp đủ 2 ô Mật khẩu mới trên Keycloak (đã hủy bấm Lưu)."
        btn_loc.click(timeout=self._action_ms)

        next_screen = self._wait_after_submit(page, KeycloakScreen.UPDATE_PASSWORD)
        err = self._read_error_alert(page) if next_screen != KeycloakScreen.DASHBOARD else ""
        return next_screen, err

    def process_account(
        self,
        account: PasswordChangeAccount,
        strategy: PasswordStrategy,
        dry_run: bool = False,
    ) -> PasswordChangeResult:
        if account.account_type != "pheduyet":
            raise ValueError(
                f"WebSecretaryPasswordChanger chỉ hỗ trợ tài khoản Bí thư (pheduyet), "
                f"tài khoản nhập liệu '{account.username}' phải đổi trên Desktop App!"
            )

        self._masker.register_secrets([account.current_password, account.target_new_password])
        try:
            candidates = strategy.generate_candidates(account.target_new_password)
        except ValueError as exc:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="pheduyet",
                status=AccountProcessStatus.CHANGE_FAILED,
                error_note=str(exc),
                timestamp=now_vn_timestamp(),
            )
        self._masker.register_secrets(candidates)

        if not account.current_password:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="pheduyet",
                status=AccountProcessStatus.LOGIN_FAILED,
                error_note="Thiếu MK bí thư hiện tại (chưa lấy MK tạm hoặc cột trống).",
                timestamp=now_vn_timestamp(),
            )

        if dry_run:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="pheduyet",
                status=AccountProcessStatus.DRY_RUN,
                error_note="[DRY-RUN] Sẽ đổi MK Bí thư qua Web ẩn danh.",
                timestamp=now_vn_timestamp(),
            )

        if self._browser is None:
            self.start()
        assert self._browser is not None

        if self._headless:
            context = self._browser.new_context(viewport={"width": 1920, "height": 1080})
        else:
            context = self._browser.new_context(no_viewport=True)
        try:
            page = context.new_page()
            if not self._headless:
                maximize_playwright_page(page, logger=self._logger)
            page.goto(self._login_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
            page.wait_for_timeout(self._settle_ms)

            # Bounded login attempts: current -> fallback target_new_password
            login_attempts: List[Tuple[str, str]] = []
            seen_pwds: set[str] = set()
            for pwd, kind in ((account.current_password, "current"), (account.target_new_password, "target")):
                if pwd and pwd not in seen_pwds:
                    seen_pwds.add(pwd)
                    login_attempts.append((pwd, kind))

            active_pwd = ""
            logged_kind = ""
            last_login_err = ""
            login_tries = 0

            for idx, (pwd, kind) in enumerate(login_attempts, start=1):
                login_tries = idx
                screen, err = self._fill_and_submit_login(page, account.username, pwd)
                if screen == KeycloakScreen.DASHBOARD:
                    note = (
                        "Đăng nhập Web bằng MK bí thư thành công (không bắt đổi MK)."
                        if kind == "current"
                        else "MK tạm sai; đã đăng nhập Web thành công bằng MK mới (không bắt đổi MK)."
                    )
                    return PasswordChangeResult(
                        row_index=account.row_index,
                        row_indices=list(account.row_indices),
                        sheet_name=account.sheet_name,
                        username=account.username,
                        account_type="pheduyet",
                        status=AccountProcessStatus.SKIPPED_NO_FORCE_CHANGE,
                        applied_password=pwd,
                        error_note=note,
                        timestamp=now_vn_timestamp(),
                        attempts=login_tries,
                    )
                if screen == KeycloakScreen.UPDATE_PASSWORD:
                    active_pwd = pwd
                    logged_kind = kind
                    break
                last_login_err = err or f"Đăng nhập Web thất bại (screen={screen.value})."
                if is_non_credential_login_error(last_login_err):
                    return PasswordChangeResult(
                        row_index=account.row_index,
                        row_indices=list(account.row_indices),
                        sheet_name=account.sheet_name,
                        username=account.username,
                        account_type="pheduyet",
                        status=AccountProcessStatus.LOGIN_FAILED,
                        error_note=self._masker.mask_text(last_login_err),
                        timestamp=now_vn_timestamp(),
                        attempts=login_tries,
                    )
                if idx < len(login_attempts):
                    self._logger.info("[%s] Đăng nhập MK tạm thất bại -> thử fallback bằng MK mục tiêu.", account.username)
                    continue
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="pheduyet",
                    status=AccountProcessStatus.LOGIN_FAILED,
                    error_note=self._masker.mask_text(last_login_err),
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
                return PasswordChangeResult(
                    row_index=account.row_index,
                    row_indices=list(account.row_indices),
                    sheet_name=account.sheet_name,
                    username=account.username,
                    account_type="pheduyet",
                    status=AccountProcessStatus.CHANGE_FAILED,
                    error_note="Không còn ứng viên mật khẩu mới khác mật khẩu hiện tại.",
                    timestamp=now_vn_timestamp(),
                )

            attempts = 0
            last_err = ""
            exhausted = False
            for idx, (sfx, cand) in enumerate(change_candidates, start=1):
                attempts = idx
                self._logger.info("[%s] Đổi MK Bí thư trên Web lần %d/%d (hậu tố=%r)...", account.username, idx, len(change_candidates), sfx)
                next_screen, err = self._fill_and_submit_new_password(page, cand)
                if next_screen == KeycloakScreen.DASHBOARD:
                    note = (
                        f"Đổi MK Bí thư thành công (hậu tố {sfx!r})."
                        if sfx or logged_kind != "current"
                        else "Đổi MK Bí thư trên Web thành công."
                    )
                    return PasswordChangeResult(
                        row_index=account.row_index,
                        row_indices=list(account.row_indices),
                        sheet_name=account.sheet_name,
                        username=account.username,
                        account_type="pheduyet",
                        status=AccountProcessStatus.SUCCESS,
                        applied_password=cand,
                        error_note=note,
                        timestamp=now_vn_timestamp(),
                        attempts=attempts,
                    )
                last_err = err or f"Không rời khỏi màn đổi MK Keycloak (screen={next_screen.value})."
                if strategy.should_retry_next_suffix(last_err):
                    if idx < len(change_candidates):
                        self._logger.info("[%s] Trùng 5 MK gần nhất -> thử hậu tố tiếp theo.", account.username)
                        continue
                    exhausted = True
                    break
                self._logger.warning("[%s] Lỗi không thuộc diện retry hậu tố -> dừng: %s", account.username, last_err)
                break

            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="pheduyet",
                status=AccountProcessStatus.PASSWORD_EXHAUSTED if exhausted else AccountProcessStatus.CHANGE_FAILED,
                error_note=self._masker.mask_text(
                    f"Đã thử hết {attempts} hậu tố mật khẩu nhưng đều lỗi: {last_err}" if exhausted else last_err
                ),
                timestamp=now_vn_timestamp(),
                attempts=attempts,
            )
        except Exception as exc:
            return PasswordChangeResult(
                row_index=account.row_index,
                row_indices=list(account.row_indices),
                sheet_name=account.sheet_name,
                username=account.username,
                account_type="pheduyet",
                status=AccountProcessStatus.ERROR,
                error_note=self._masker.mask_text(f"Lỗi ngoại lệ khi đổi MK Bí thư trên Web: {exc}"),
                timestamp=now_vn_timestamp(),
            )
        finally:
            try:
                context.close()
            except Exception:
                pass
