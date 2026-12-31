"""Playwright Web Automation Driver for https://kekhaivtvl.dcs.vn/ (v1.2.163 live-verified).

Covers Steps 2, 9, and 10 for the Secretary account (`Đầu mối xã duyệt`):
- Uses Keycloak SSO login (`/auth/realms/vtvl/...` -> `input[name="username"]`, `input[name="password"]`).
- Exact routes verified live:
  - `/tra-lai-phe-duyet` (Gói hồ sơ bị trả lại)
  - `/hang-cho-phe-duyet` (Hàng chờ phê duyệt — 2 independent cards: Nhóm A · HĐND + UBND xã, Nhóm B · Đảng ủy + MTTQ xã)
  - `/ho-so-don-vi` (Hồ sơ theo đơn vị — commune/ward tree)
"""
import logging
import re
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from playwright.sync_api import Browser, BrowserContext, Locator, Page, Playwright, sync_playwright

from .admin_web_driver import find_system_chrome_exe, maximize_playwright_page
from .constants import PACKAGING_GROUP_LABELS, PackagingGroup, WorkflowStep
from .logger_setup import get_secret_masker
from .models import (
    AutomationError,
    Credentials,
    NetworkError,
    RunConfig,
    SessionExpiredError,
    UnitInput,
)
from .selectors import load_selectors, selector_list
from .validator import (
    UNIT_CODE_REGEX,
    contains_exact_unit_code,
    extract_commune_code_prefix,
    extract_core_unit_name,
    extract_explicit_localities,
    normalize_text,
    normalize_vn_tone_and_abbrevs,
    strip_vietnamese_accents,
    unit_names_match,
)

VERSION_REGEX = re.compile(r"\bV\d+\b", re.IGNORECASE)
UNIT_CODE_IN_ROW_REGEX = re.compile(r"[A-ZĐ]{1,4}-[A-Z0-9]+(?:\.[A-Z0-9]+)*", re.IGNORECASE)


class VTVLWebDriver:
    """Controls the VTVL Web portal for the Secretary account (Steps 2, 9, 10)."""

    def __init__(self, config: RunConfig, logger: logging.Logger):
        self.config = config
        self.logger = logger
        self.selectors = load_selectors()
        self._pw: Optional[Playwright] = None
        self._browser: Optional[Browser] = None
        self._context: Optional[BrowserContext] = None
        self._page: Optional[Page] = None
        self._current_user: Optional[str] = None

    def start(self) -> None:
        if self._page is not None and not self._page.is_closed():
            return
        self.logger.info("Khởi động trình duyệt Web (Playwright)...")
        self._pw = sync_playwright().start()
        base_kwargs: Dict[str, Any] = {
            "headless": self.config.headless_web,
            "args": ["--start-maximized"],
        }
        chrome_exe = find_system_chrome_exe()
        system_attempts: List[Tuple[str, Dict[str, Any]]] = [
            ("Google Chrome", {**base_kwargs, "channel": "chrome"}),
        ]
        if chrome_exe is not None:
            system_attempts.append(
                ("Google Chrome (exe)", {**base_kwargs, "executable_path": str(chrome_exe)})
            )
        system_attempts.append(("Microsoft Edge", {**base_kwargs, "channel": "msedge"}))
        bundled_attempt: List[Tuple[str, Dict[str, Any]]] = [("Chromium Playwright", dict(base_kwargs))]

        # Always fall back seamlessly between system Chrome/Edge and Playwright Chromium so machines
        # without ms-playwright binaries (or with older config.json use_installed_chrome=false) never fail!
        attempts = (
            system_attempts + bundled_attempt
            if self.config.use_installed_chrome
            else bundled_attempt + system_attempts
        )

        last_exc: Optional[Exception] = None
        for label, kwargs in attempts:
            try:
                self._browser = self._pw.chromium.launch(**kwargs)
                self.logger.info(f"Đã mở trình duyệt Web bằng {label}.")
                break
            except Exception as exc:
                last_exc = exc
                self.logger.warning(f"Không mở được {label} ({exc}), thử trình duyệt kế tiếp...")

        if self._browser is None:
            try:
                self._pw.stop()
            except Exception:
                pass
            self._pw = None
            raise AutomationError(
                "Không thể mở trình duyệt Web cho tài khoản Bí thư "
                "(đã tự thử Google Chrome, Microsoft Edge và Chromium Playwright). "
                "Vui lòng cài đặt Google Chrome hoặc Microsoft Edge trên máy rồi thử lại. "
                f"Chi tiết: {last_exc}",
                step=WorkflowStep.STEP_2_WEB_RETURN,
            ) from last_exc

        if self.config.headless_web:
            self._context = self._browser.new_context(viewport={"width": 1920, "height": 1080})
        else:
            self._context = self._browser.new_context(no_viewport=True)
        self._page = self._context.new_page()
        self._page.set_default_timeout(self.config.action_timeout_sec * 1000)
        if not self.config.headless_web:
            maximize_playwright_page(self._page, logger=self.logger)

    def close(self) -> None:
        for obj_name in ("_page", "_context", "_browser", "_pw"):
            obj = getattr(self, obj_name, None)
            if obj is not None:
                try:
                    if obj_name == "_pw":
                        obj.stop()
                    else:
                        obj.close()
                except Exception:
                    pass
                setattr(self, obj_name, None)
        self._current_user = None

    @property
    def page(self) -> Page:
        if self._page is None or self._page.is_closed():
            self.start()
        assert self._page is not None
        return self._page

    def _base_url(self) -> str:
        return self.config.web_url.rstrip("/")

    def capture_screenshot(self, path: Path) -> str:
        try:
            if self._page is not None and not self._page.is_closed():
                path.parent.mkdir(parents=True, exist_ok=True)
                self._page.screenshot(path=str(path), full_page=True)
                return str(path)
        except Exception as exc:
            self.logger.warning(f"Không chụp được ảnh màn hình Web: {exc}")
        return ""

    def _find_first_visible(self, candidates: List[str], timeout_ms: int = 5000) -> Optional[Locator]:
        deadline = time.monotonic() + (timeout_ms / 1000.0)
        while time.monotonic() <= deadline:
            for sel in candidates:
                try:
                    loc = self.page.locator(sel).first
                    if loc.count() > 0 and loc.is_visible():
                        return loc
                except Exception:
                    continue
            time.sleep(0.25)
        return None

    def _safe_body_text(self) -> str:
        try:
            return self.page.inner_text("body")
        except Exception:
            return ""

    def _is_on_login_page(self) -> bool:
        try:
            url = (self.page.url or "").lower()
            # While Keycloak is authenticating/reloading under /auth/realms/ or /login, ALWAYS treat
            # as still on the login page so a brief DOM-reload blank frame never falsely counts as logged in!
            if "/auth/realms/" in url or "/login" in url:
                return True
            pwd = self.page.locator('input[type="password"]').first
            return pwd.count() > 0 and pwd.is_visible()
        except Exception:
            return False

    def _check_network_and_session(self) -> None:
        try:
            if self.page.evaluate("() => navigator.onLine") is False:
                raise NetworkError("Trình duyệt mất kết nối mạng (offline).")
        except NetworkError:
            raise
        except Exception:
            pass

        body = self._safe_body_text()
        for err in [
            "ERR_INTERNET_DISCONNECTED",
            "ERR_NAME_NOT_RESOLVED",
            "ERR_CONNECTION_REFUSED",
            "502 Bad Gateway",
            "504 Gateway Time-out",
        ]:
            if err.lower() in body.lower():
                raise NetworkError(f"Lỗi kết nối mạng trên Web: phát hiện '{err}'.")

        if self._is_on_login_page() and self._current_user:
            raise SessionExpiredError("Phiên đăng nhập Web Bí thư đã hết hạn (chuyển về Keycloak login).")

    def _wait_network_idle(self, timeout_sec: Optional[int] = None) -> None:
        t = (timeout_sec or self.config.action_timeout_sec) * 1000
        try:
            self.page.wait_for_load_state("networkidle", timeout=min(t, 12000))
        except Exception:
            pass
        deadline = time.monotonic() + min(timeout_sec or 15, 20)
        while time.monotonic() < deadline:
            try:
                loading = self.page.locator('[class*="spinner"]:visible, [class*="loading"]:visible, [aria-busy="true"]:visible')
                if loading.count() == 0:
                    break
            except Exception:
                break
            time.sleep(0.25)

    def ensure_logged_in(
        self,
        creds: Credentials,
        force_relogin: bool = False,
        step: str = WorkflowStep.STEP_2_WEB_RETURN.value,
    ) -> None:
        get_secret_masker().register_secret(creds.password)
        self.start()
        if not self.config.headless_web:
            maximize_playwright_page(self.page, logger=self.logger)
        if not force_relogin and self._current_user == creds.username:
            try:
                if self.page.url.startswith(self._base_url()) and not self._is_on_login_page():
                    return
            except Exception:
                pass

        if self._current_user and self._current_user != creds.username:
            self.logout()

        self.logger.info(f"[Web] Mở {self._base_url()} và đăng nhập tài khoản Bí thư '{creds.username}'...")
        try:
            self.page.goto(self._base_url(), wait_until="domcontentloaded", timeout=self.config.action_timeout_sec * 1000)
        except Exception as exc:
            raise NetworkError(f"Không truy cập được {self._base_url()}: {exc}") from exc

        self._wait_network_idle(15)

        if not self._is_on_login_page() and self._current_user != creds.username:
            self.logout()
            self.page.goto(self._base_url(), wait_until="domcontentloaded")
            self._wait_network_idle(10)

        if self._is_on_login_page():
            user_in = self._find_first_visible(selector_list(self.selectors, "web", "login", "username"), timeout_ms=12000)
            pwd_in = self._find_first_visible(selector_list(self.selectors, "web", "login", "password"), timeout_ms=8000)
            submit_btn = self._find_first_visible(selector_list(self.selectors, "web", "login", "submit_btn"), timeout_ms=8000)

            if not user_in or not pwd_in or not submit_btn:
                raise AutomationError("Không tìm thấy ô đăng nhập Keycloak trên cổng Web.", step=step)

            filled_ok = False
            for _fill_try in range(3):
                user_in = self._find_first_visible(selector_list(self.selectors, "web", "login", "username"), timeout_ms=8000)
                pwd_in = self._find_first_visible(selector_list(self.selectors, "web", "login", "password"), timeout_ms=8000)
                if not user_in or not pwd_in:
                    time.sleep(0.3)
                    continue
                user_in.fill("")
                user_in.fill(creds.username)
                pwd_in.fill("")
                pwd_in.fill(creds.password)
                # Brief settle to verify React/Keycloak hydration did not wipe inputs
                time.sleep(0.25)
                try:
                    u_got = user_in.input_value()
                    p_got = pwd_in.input_value()
                    if u_got == creds.username and p_got == creds.password:
                        filled_ok = True
                        break
                except Exception as exc:
                    self.logger.warning(f"[Web] Lỗi đọc lại ô TK/MK sau khi điền (lần {_fill_try + 1}/3): {exc}")
                time.sleep(0.35)

            # Final strict verification: NEVER click 'Đăng nhập' unless BOTH TK & MK match 100%!
            if not filled_ok:
                raise AutomationError(
                    f"Không điền khớp được TK/MK lên form Web Keycloak cho '{creds.username}' sau 3 lần thử — hủy bấm Đăng nhập để tránh sai lượt!",
                    step=step,
                )
            try:
                u_got = user_in.input_value()
                p_got = pwd_in.input_value()
            except Exception as exc:
                raise AutomationError(
                    f"Không thể xác minh nội dung ô TK/MK trước khi bấm Đăng nhập Web: {exc}",
                    step=step,
                ) from exc
            if u_got != creds.username or p_got != creds.password:
                raise AutomationError(
                    f"Ô TK/MK trên Web Keycloak bị thay đổi trước khi bấm Đăng nhập (TK len={len(u_got)}/{len(creds.username)}, MK len={len(p_got)}/{len(creds.password)}).",
                    step=step,
                )

            submit_btn = self._find_first_visible(selector_list(self.selectors, "web", "login", "submit_btn"), timeout_ms=8000)
            if not submit_btn or submit_btn.is_disabled():
                raise AutomationError("Nút Đăng nhập trên cổng Web không khả dụng.", step=step)

            self.logger.info(f"[Web] Đã xác minh điền đủ TK '{creds.username}' & MK ({len(creds.password)} ký tự) -> bấm 'Đăng nhập'...")
            submit_btn.click()

            deadline = time.monotonic() + self.config.action_timeout_sec
            while time.monotonic() < deadline:
                if not self._is_on_login_page():
                    self._wait_network_idle(12)
                    self._current_user = creds.username
                    self.logger.info(f"[Web] Đăng nhập thành công tài khoản '{creds.username}' ({self.page.url}).")
                    return
                cur_url_low = (self.page.url or "").lower()
                if "required-action" in cur_url_low or "update_password" in cur_url_low:
                    raise AutomationError(
                        f"Tài khoản Bí thư '{creds.username}' đang bị hệ thống BẮT BUỘC ĐỔI MẬT KHẨU LẦN ĐẦU. "
                        f"Hãy chạy Chế độ 1 (Lấy & đổi TK/MK) để đổi mật khẩu trước khi nhập liệu!",
                        step=step,
                        detail={"no_retry": True},
                    )
                body_low = self._safe_body_text().lower()
                for bad in [
                    "tạm khóa",
                    "khóa tạm",
                    "bị khóa",
                    "account is disabled",
                    "temporarily disabled",
                    "không đúng",
                    "sai mật khẩu",
                    "invalid username",
                    "thất bại",
                ]:
                    if bad in body_low:
                        raise AutomationError(
                            f"Đăng nhập Web tài khoản Bí thư '{creds.username}' thất bại ('{bad}').",
                            step=step,
                            detail={
                                "no_retry": bad
                                in (
                                    "tạm khóa",
                                    "khóa tạm",
                                    "bị khóa",
                                    "account is disabled",
                                    "temporarily disabled",
                                    "không đúng",
                                    "sai mật khẩu",
                                    "invalid username",
                                )
                            },
                        )
                time.sleep(0.4)

            raise AutomationError(f"Quá thời gian chờ đăng nhập Web cho '{creds.username}'.", step=step)

        self._current_user = creds.username

    def logout(self) -> None:
        try:
            logout_btn = self._find_first_visible(selector_list(self.selectors, "web", "login", "logout_btn"), timeout_ms=2000)
            if logout_btn:
                logout_btn.click()
                self._wait_network_idle(10)
            else:
                if self._context:
                    self._context.clear_cookies()
                self.page.evaluate("() => { localStorage.clear(); sessionStorage.clear(); }")
        except Exception:
            pass
        self._current_user = None

    def _goto_route(self, route: str, step: str, wait_selector: Optional[str] = None) -> None:
        self._check_network_and_session()
        # Prefer clicking sidebar <a href="..."> to keep SPA state, fallback to direct goto
        link = self.page.locator(f'a[href="{route}"]').first
        if link.count() > 0 and link.is_visible():
            link.click()
        else:
            self.page.goto(f"{self._base_url()}{route}", wait_until="domcontentloaded")

        # Wait until SPA URL actually switches to target route
        url_deadline = time.monotonic() + 10.0
        while time.monotonic() < url_deadline:
            if route in (self.page.url or ""):
                break
            time.sleep(0.15)

        self._wait_network_idle(15)
        if wait_selector:
            try:
                self.page.wait_for_selector(wait_selector, timeout=min(self.config.action_timeout_sec, 20) * 1000)
            except Exception:
                pass
        time.sleep(0.5)
        self._check_network_and_session()

    def _extract_version(self, text: str) -> str:
        m = VERSION_REGEX.search(text or "")
        return m.group(0).upper() if m else ""

    def _wait_for_approval_queue_loaded(self, timeout_sec: float = 20.0) -> None:
        """Wait until /hang-cho-phe-duyet finishes fetching and rendering unit table rows."""
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() < deadline:
            self._check_network_and_session()
            try:
                rows = self.page.locator("table tbody tr")
                cnt = rows.count()
                if cnt > 0:
                    for i in range(min(cnt, 5)):
                        txt = normalize_text(rows.nth(i).inner_text())
                        if UNIT_CODE_IN_ROW_REGEX.search(txt) or any(
                            k in txt.lower()
                            for k in ("chưa tạo", "đã phê duyệt", "chờ phê duyệt", "yêu cầu bổ sung", "bị trả lại", "không có đơn vị")
                        ):
                            return
            except Exception:
                pass
            time.sleep(0.4)

    def _clear_search_inputs(self) -> None:
        try:
            inputs = self.page.locator('input[placeholder*="Tìm"]')
            for i in range(inputs.count()):
                inp = inputs.nth(i)
                if inp.is_visible() and (inp.input_value() or "").strip():
                    inp.fill("")
                    time.sleep(0.3)
        except Exception:
            pass

    def _scan_visible_tr_for_code(self, unit_code: str) -> Optional[Locator]:
        rows = self.page.locator("table tbody tr")
        for i in range(rows.count()):
            r = rows.nth(i)
            try:
                txt = normalize_text(r.inner_text())
                if contains_exact_unit_code(txt, unit_code):
                    return r
            except Exception:
                continue
        return None

    def _find_unit_tr_on_approval_queue(
        self,
        unit_code: str,
        unit_name: str = "",
        timeout_sec: float = 20.0,
    ) -> Optional[Locator]:
        """Locate the exact <tr> in /hang-cho-phe-duyet containing unit_code.
        Waits for async React tables to finish loading, scans all loaded rows, and if the
        commune has >20 units (paginated), falls back to searching by unit_name in 'Tìm đơn vị'.
        """
        self._wait_for_approval_queue_loaded(timeout_sec=timeout_sec)

        # Wait briefly in case Group A & Group B tables populate asynchronously in separate requests
        scan_deadline = time.monotonic() + min(8.0, timeout_sec)
        while time.monotonic() < scan_deadline:
            found = self._scan_visible_tr_for_code(unit_code)
            if found is not None:
                try:
                    found.scroll_into_view_if_needed()
                except Exception:
                    pass
                return found
            # If both Nhóm A & Nhóm B tables already rendered rows, no need to keep polling blindly
            if self.page.locator("table").count() >= 2:
                t0 = self.page.locator("table").nth(0).locator("tbody tr").count()
                t1 = self.page.locator("table").nth(1).locator("tbody tr").count()
                if t0 > 0 and t1 > 0:
                    break
            time.sleep(0.4)

        # Fallback for communes with >20 units per group (paginated): search by unit_name variants
        # Note: live portal 'Tìm đơn vị' filters by unit NAME, not unit code.
        if unit_name:
            search_terms: List[str] = []
            for cand in (
                unit_name,
                extract_core_unit_name(unit_name),
                normalize_vn_tone_and_abbrevs(unit_name),
            ):
                c_clean = cand.strip()
                if c_clean and c_clean.casefold() not in {s.casefold() for s in search_terms}:
                    search_terms.append(c_clean)

            inputs = self.page.locator('input[placeholder*="Tìm"]')
            for term in search_terms:
                for idx in range(inputs.count()):
                    inp = inputs.nth(idx)
                    try:
                        if not inp.is_visible():
                            continue
                        inp.fill("")
                        inp.fill(term)
                        time.sleep(0.8)
                        found = self._scan_visible_tr_for_code(unit_code)
                        if found is not None:
                            try:
                                found.scroll_into_view_if_needed()
                            except Exception:
                                pass
                            return found
                        inp.fill("")
                        time.sleep(0.3)
                    except Exception:
                        continue

        return None

    def _classify_packaging_group(self, unit_code: str, unit_name: str, context_text: str = "") -> PackagingGroup:
        combined = f"{unit_name} {context_text}".lower()
        code_up = unit_code.upper()
        if code_up.startswith(("Đ-", "D-", "MT-")):
            return PackagingGroup.DANG_MTTQ
        if code_up.startswith(("CP-", "QH-")):
            return PackagingGroup.HDND_UBND
        if any(k in combined for k in ["nhóm b", "đảng ủy", "đảng uỷ", "mặt trận", "mttq", "khối đảng"]):
            return PackagingGroup.DANG_MTTQ
        if any(k in combined for k in ["nhóm a", "ubnd", "hđnd", "ủy ban nhân dân", "hội đồng nhân dân", "trung tâm dịch vụ", "trường ", "trạm y tế"]):
            return PackagingGroup.HDND_UBND
        return PackagingGroup.UNKNOWN

    # ------------------------------------------------------------------
    # STEP 2A (3-tier Upper Secretary) & STEP 2 (Lower Secretary) Return
    # ------------------------------------------------------------------
    def _upper_row_matches_commune(self, row_text: str, unit: UnitInput) -> bool:
        """Match a commune/lower-tier package row on the Upper Secretary (Provincial) portal.

        Supports BOTH:
        - Commune code prefix match (e.g. 'T01X00598' from 'QH-T01X00598.00' / 'CP-T01X00598.00.U003')
        - Explicit commune/ward locality match (e.g. 'Thượng Cát' / 'Thuận An' or slug 'thuongcat' from lower secretary username)
        Respects group tag ('nhóm UBND/HĐND' vs 'nhóm Đảng/MTTQ') whenever the row states a group.
        """
        norm = normalize_text(row_text)
        if not norm:
            return False
        low = norm.lower()

        # If row explicitly declares a packaging group, ensure it matches the unit's group
        unit_group = self._classify_packaging_group(unit.unit_code, unit.excel_meta.unit_name)
        row_has_ubnd_group = any(k in low for k in ("nhóm ubnd", "ubnd/hđnd", "hđnd + ubnd", "nhóm a", "khối chính quyền"))
        row_has_dang_group = any(k in low for k in ("nhóm đảng", "đảng/mttq", "đảng ủy + mttq", "nhóm b", "khối đảng"))
        if unit_group == PackagingGroup.HDND_UBND and row_has_dang_group and not row_has_ubnd_group:
            return False
        if unit_group == PackagingGroup.DANG_MTTQ and row_has_ubnd_group and not row_has_dang_group:
            return False

        # 1. Commune code prefix match (e.g. T01X00598)
        comm_prefix = extract_commune_code_prefix(unit.unit_code)
        if comm_prefix and re.search(r"(?<![A-Z0-9])" + re.escape(comm_prefix) + r"(?![A-Z0-9])", norm, re.IGNORECASE):
            return True

        # 2. Explicit locality overlap (e.g. 'thuong cat' in 'Đảng ủy phường Thượng Cát')
        row_locs = extract_explicit_localities(norm)
        unit_locs = extract_explicit_localities(unit.excel_meta.unit_name)
        if unit_locs and row_locs and (set(unit_locs) & set(row_locs)):
            return True

        # 3. Compact ASCII slug from lower secretary username (e.g. 'pheduyet_tinh_xamau' -> 'xamau')
        if unit.secretary_creds and unit.secretary_creds.username:
            parts = [p for p in unit.secretary_creds.username.lower().split("_") if p]
            slug = parts[-1] if len(parts) >= 2 else ""
            if len(slug) >= 4:
                if row_locs and any(loc.replace(" ", "") == slug for loc in row_locs):
                    return True
                row_compact = re.sub(r"[^a-z0-9]+", "", strip_vietnamese_accents(low))
                if f"xa{slug}" in row_compact or f"phuong{slug}" in row_compact or f"thitran{slug}" in row_compact:
                    return True
        return False

    def _narrow_upper_matches_by_group(
        self, matches: List[Tuple[str, Locator]], unit: UnitInput
    ) -> List[Tuple[str, Locator]]:
        """When multiple rows/checkboxes match the same commune on the Upper Secretary portal
        (e.g. 'UBND xã Thuận An' and 'Đảng ủy xã Thuận An'), narrow by agency packaging group."""
        if len(matches) <= 1:
            return matches
        unit_group = self._classify_packaging_group(unit.unit_code, unit.excel_meta.unit_name)
        if unit_group not in (PackagingGroup.HDND_UBND, PackagingGroup.DANG_MTTQ):
            return matches
        narrowed: List[Tuple[str, Locator]] = []
        for txt, loc in matches:
            low = txt.lower()
            is_ubnd = any(
                k in low for k in ("ủy ban nhân dân", "uỷ ban nhân dân", "ubnd", "hội đồng nhân dân", "hđnd", "chính quyền")
            )
            is_dang = any(k in low for k in ("đảng ủy", "đảng uỷ", "mặt trận tổ quốc", "mttq", "khối đảng"))
            if unit_group == PackagingGroup.HDND_UBND and is_ubnd and not is_dang:
                narrowed.append((txt, loc))
            elif unit_group == PackagingGroup.DANG_MTTQ and is_dang and not is_ubnd:
                narrowed.append((txt, loc))
        return narrowed if len(narrowed) == 1 else matches

    def _scan_visible_tr_for_upper_commune(self, unit: UnitInput) -> List[Tuple[str, Locator]]:
        rows = self.page.locator("table tbody tr")
        matches: List[Tuple[str, Locator]] = []
        for i in range(rows.count()):
            r = rows.nth(i)
            try:
                txt = normalize_text(r.inner_text())
                if txt and self._upper_row_matches_commune(txt, unit):
                    matches.append((txt, r))
            except Exception:
                continue
        return self._narrow_upper_matches_by_group(matches, unit)

    def _find_upper_row_on_approval_queue(
        self,
        unit: UnitInput,
        step: str,
        timeout_sec: float = 20.0,
    ) -> Tuple[Optional[Locator], bool]:
        """Locate the target row on the Upper Secretary (Provincial) portal.

        Returns (row_locator, is_exact_unit_match):
          - Priority 1: exact unit code row (identical to 2-tier Secretary portal).
          - Priority 2: unique commune/lower-tier package row matching commune code/locality + group.
        """
        # Priority 1: exact unit row
        exact_row = self._find_unit_tr_on_approval_queue(
            unit.unit_code, unit_name=unit.excel_meta.unit_name, timeout_sec=timeout_sec
        )
        if exact_row is not None:
            return exact_row, True

        # Priority 2: commune/lower-tier package row (scan visible rows first, then search inputs)
        self._clear_search_inputs()
        matches = self._scan_visible_tr_for_upper_commune(unit)
        if not matches:
            search_terms: List[str] = []
            comm_prefix = extract_commune_code_prefix(unit.unit_code)
            if comm_prefix:
                search_terms.append(comm_prefix)
            # Extract original accented locality phrase (e.g. 'Thượng Cát') for Vietnamese search boxes
            m_loc = re.search(
                r"\b(?:xã|phường|thị\s+trấn)\s+([^()\-–—,/•·|:\n]+)",
                normalize_text(unit.excel_meta.unit_name),
                re.IGNORECASE,
            )
            if m_loc:
                loc_phrase = m_loc.group(1).strip()
                if loc_phrase and loc_phrase not in search_terms:
                    search_terms.append(loc_phrase)
            for loc in extract_explicit_localities(unit.excel_meta.unit_name):
                if loc and loc not in search_terms:
                    search_terms.append(loc)

            inputs = self.page.locator('input[placeholder*="Tìm"]')
            for term in search_terms:
                for idx in range(inputs.count()):
                    inp = inputs.nth(idx)
                    try:
                        if not inp.is_visible():
                            continue
                        inp.fill("")
                        inp.fill(term)
                        time.sleep(0.8)
                        matches = self._scan_visible_tr_for_upper_commune(unit)
                        if matches:
                            break
                        inp.fill("")
                        time.sleep(0.3)
                    except Exception:
                        continue
                if matches:
                    break

        if len(matches) == 1:
            try:
                matches[0][1].scroll_into_view_if_needed()
            except Exception:
                pass
            return matches[0][1], False
        if len(matches) > 1:
            ambig = "; ".join(m[0][:80] for m in matches[:4])
            raise AutomationError(
                f"Tìm thấy {len(matches)} dòng trùng khớp cho '{unit.unit_code}' trên tài khoản Bí thư Cấp trên: {ambig}. "
                f"Dừng để tránh trả nhầm gói!",
                step=step,
            )
        return None, False

    def step2a_upper_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict[str, Any]:
        """Step 2A (3-tier mode ONLY): Log into Upper Secretary (Provincial) Web account and
        return the target unit/commune package down to the Lower Secretary (Commune) account.
        Executes the exact same Web return operations as Step 2!
        """
        step = WorkflowStep.STEP_2A_WEB_UPPER_RETURN.value
        if unit.upper_secretary_creds is None:
            raise AutomationError(
                f"Chế độ 3 cấp yêu cầu tài khoản Bí thư Cấp trên (Dòng 1 trong file .txt) cho '{unit.unit_code}'.",
                step=step,
            )
        return self._return_profile_common(
            unit=unit,
            creds=unit.upper_secretary_creds,
            step=step,
            is_upper_tier=True,
            expected_version=expected_version,
        )

    def step2_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict[str, Any]:
        """Step 2 (2-tier Secretary or 3-tier Lower Secretary): Return profile on Web down to unit."""
        step = WorkflowStep.STEP_2_WEB_RETURN.value
        return self._return_profile_common(
            unit=unit,
            creds=unit.secretary_creds,
            step=step,
            is_upper_tier=False,
            expected_version=expected_version,
        )

    def _return_profile_common(
        self,
        unit: UnitInput,
        creds: Credentials,
        step: str,
        is_upper_tier: bool,
        expected_version: str = "",
    ) -> Dict[str, Any]:
        """Shared live-calibrated Web return flow for both Upper Secretary (Step 2A) and Lower Secretary (Step 2B):
        1. Inspect `/tra-lai-phe-duyet` + `/hang-cho-phe-duyet`.
        2. If ALREADY returned (`Yêu cầu bổ sung` / `Đã trả về đơn vị` / `Đã trả xuống` / `Bị trả lại`):
           verify identity & version -> mark step complete (Rule #6).
        3. If `Chờ phê duyệt` with direct `Trả lại` button -> click `Trả lại` -> enter reason -> confirm.
        4. If `Đã phê duyệt` inside returned parent package -> `/tra-lai-phe-duyet` -> `Trả gói con xuống cấp dưới`
           -> select exact matching checkbox -> enter reason -> confirm.
        5. Re-verify status on `/hang-cho-phe-duyet` actually changed!
        """
        tag = "Bước 2A (Cấp trên)" if is_upper_tier else "Bước 2"
        self.ensure_logged_in(creds, step=step)

        # First visit /tra-lai-phe-duyet as required so we inspect any parent returned package context
        self._goto_route("/tra-lai-phe-duyet", step, wait_selector="table")
        returned_page_body = normalize_text(self._safe_body_text())
        has_returned_package_on_page = (
            bool(returned_page_body)
            and "không có gói nào bị cấp trên trả lại" not in returned_page_body.lower()
        )

        # Also inspect target row on /hang-cho-phe-duyet (displays exact code, name, version, status, actions)
        self._goto_route("/hang-cho-phe-duyet", step, wait_selector="table tbody tr")
        is_exact_unit_match = True
        if is_upper_tier:
            row, is_exact_unit_match = self._find_upper_row_on_approval_queue(unit, step=step)
        else:
            row = self._find_unit_tr_on_approval_queue(unit.unit_code, unit_name=unit.excel_meta.unit_name)

        if row is None:
            role_lbl = "Bí thư Cấp trên" if is_upper_tier else "Bí thư"
            raise AutomationError(
                f"Không tìm thấy đơn vị/gói tương ứng mã '{unit.unit_code}' ({unit.excel_meta.unit_name}) "
                f"trên giao diện Hàng chờ phê duyệt của {role_lbl}.",
                step=step,
            )

        row_text = normalize_text(row.inner_text())
        if is_exact_unit_match:
            if not contains_exact_unit_code(row_text, unit.unit_code):
                raise AutomationError(f"Dòng không khớp mã đơn vị '{unit.unit_code}': {row_text[:200]}", step=step)
            if not unit_names_match(unit.excel_meta.unit_name, row_text):
                raise AutomationError(
                    f"Tên đơn vị trên Web không khớp Excel ('{unit.excel_meta.unit_name}'): {row_text[:200]}",
                    step=step,
                )
        else:
            if not self._upper_row_matches_commune(row_text, unit):
                raise AutomationError(
                    f"Dòng gói cấp dưới trên Web Cấp trên không khớp '{unit.unit_code} - {unit.excel_meta.unit_name}': {row_text[:200]}",
                    step=step,
                )

        ui_version = self._extract_version(row_text)
        row_low = row_text.lower()

        already_returned_markers = [
            "yêu cầu bổ sung",
            "đã trả về đơn vị",
            "đã trả về cấp dưới",
            "đã trả xuống",
            "bị trả lại",
            "chờ đơn vị kê khai lại",
            "đang kê khai",
        ]
        # Case A: Already returned beforehand (Rule #6)
        if any(m in row_low for m in already_returned_markers):
            if not ui_version and is_exact_unit_match:
                raise AutomationError(
                    f"Hồ sơ '{unit.unit_code}' có trạng thái đã trả về nhưng KHÔNG đọc được phiên bản hồ sơ để đối chiếu.",
                    step=step,
                    detail={"row_text": row_text},
                )
            if expected_version and ui_version and ui_version.upper() != expected_version.upper():
                raise AutomationError(
                    f"Phiên bản hồ sơ đã trả từ trước ({ui_version}) không khớp phiên bản ghi nhận ({expected_version}).",
                    step=step,
                )
            self.logger.info(
                f"[{tag}] '{unit.unit_code}' ({unit.excel_meta.unit_name}, {ui_version or 'gói cấp dưới'}) "
                f"đã ở trạng thái trả về từ trước và khớp thông tin -> coi {tag} hoàn tất."
            )
            return {
                "already_returned": True,
                "profile_version": ui_version,
                "status_return": f"Đã trả từ trước ({ui_version})" if ui_version else "Đã trả từ trước",
            }

        # Case B: Target row is 'Chờ phê duyệt' with direct 'Trả lại' button right on the row
        row_return_btn = row.locator('button:has-text("Trả lại")').first
        if row_return_btn.count() > 0:
            row_return_btn.scroll_into_view_if_needed()
        if row_return_btn.count() > 0 and row_return_btn.is_visible() and not row_return_btn.is_disabled():
            self.logger.info(
                f"[{tag}] '{unit.unit_code}' ({ui_version or row_text[:60]}) đang 'Chờ phê duyệt' -> bấm 'Trả lại' trực tiếp..."
            )
            row_return_btn.click()
            time.sleep(0.5)
            self._submit_return_dialog(step)
        else:
            # Case C: Target row is 'Đã phê duyệt' (no direct 'Trả lại' button yet).
            # Handle ALL 3 live VTVL portal pathways in exact priority:
            #   C1. No returned package at /tra-lai-phe-duyet & row has 'Hủy phê duyệt' / 'Hủy duyệt' button
            #       -> cancel approval on the row -> wait for 'Trả lại' -> return to unit!
            #   C2. No returned package at /tra-lai-phe-duyet & group card has 'Hủy giao nộp' button
            #       (commune submitted package to upper tier, upper tier hasn't approved/returned yet)
            #       -> click 'Hủy giao nộp' -> cancel row approval if shown -> click 'Trả lại'!
            #   C3. Upper tier returned the parent package -> /tra-lai-phe-duyet -> 'Trả gói con xuống cấp dưới'!
            handled_via_approval_queue = False
            unit_group = self._classify_packaging_group(unit.unit_code, unit.excel_meta.unit_name, returned_page_body)
            pkg_kw_chk = "ubnd" if unit_group == PackagingGroup.HDND_UBND else "đảng"
            has_returned_pkg_for_group = has_returned_package_on_page and (pkg_kw_chk in returned_page_body.lower())

            if not has_returned_pkg_for_group and not is_upper_tier:
                handled_via_approval_queue = self._try_cancel_and_return_on_approval_queue(
                    unit=unit,
                    row=row,
                    group=unit_group,
                    step=step,
                    tag=tag,
                )

            if not handled_via_approval_queue:
                # Case C3: Already 'Đã phê duyệt' inside a returned parent package -> return via /tra-lai-phe-duyet
                self.logger.info(
                    f"[{tag}] '{unit.unit_code}' ({ui_version}) đang ở trạng thái '{row_text[:100]}' "
                    f"-> sang 'Gói hồ sơ bị trả lại' bấm 'Trả gói con xuống cấp dưới'..."
                )
                self._goto_route("/tra-lai-phe-duyet", step, wait_selector="table tbody tr")
                group = unit_group
                pkg_kw = "ubnd" if group == PackagingGroup.HDND_UBND else "đảng"
                pkg_row = None
                if is_upper_tier:
                    upper_ret_matches = self._scan_visible_tr_for_upper_commune(unit)
                    if len(upper_ret_matches) == 1:
                        pkg_row = upper_ret_matches[0][1]
                if pkg_row is None:
                    cand_pkg = self.page.locator(f'table tbody tr:has-text("{pkg_kw}")').first
                    if cand_pkg.count() > 0 and cand_pkg.is_visible():
                        pkg_row = cand_pkg
                if pkg_row is not None:
                    vbtn = pkg_row.locator('button:has-text("Xem gói")').first
                    if vbtn.count() > 0 and vbtn.is_visible():
                        vbtn.click()
                        self._wait_network_idle(10)

                sub_ret_btn = self._find_first_visible(
                    ['button:has-text("Trả gói con xuống cấp dưới")'] + selector_list(self.selectors, "web", "common", "return_package_btn"),
                    timeout_ms=8000,
                )
                if not sub_ret_btn or sub_ret_btn.is_disabled():
                    ret_low = self._safe_body_text().lower()
                    if "không có gói nào bị cấp trên trả lại" in ret_low and "đã phê duyệt" in row_low:
                        raise AutomationError(
                            f"Đơn vị/gói '{unit.unit_code}' ({ui_version}) đã ở trạng thái 'Đã phê duyệt', "
                            f"không có nút 'Hủy phê duyệt'/'Hủy giao nộp' trên Hàng chờ phê duyệt và hiện KHÔNG có gói nào "
                            f"bị cấp trên trả lại (gói đã bị cấp trên khóa hoặc phê duyệt).",
                            step=step,
                            detail={"no_retry": True},
                        )
                    raise AutomationError(
                        f"Không tìm thấy nút trả lại khả dụng cho '{unit.unit_code}' cả trên Hàng chờ phê duyệt và Gói hồ sơ bị trả lại.",
                        step=step,
                    )
                sub_ret_btn.click()
                time.sleep(0.6)

                # Inside 'Trả gói con xuống cấp dưới' dialog: match exact unit (or unique commune package on upper tier)
                dlg = self._find_first_visible(
                    [
                        '[role="dialog"]:has-text("Trả gói con")',
                        '.fixed:has-text("Trả gói con xuống cấp dưới")',
                        '[role="dialog"]',
                    ],
                    timeout_ms=6000,
                )
                if dlg is not None:
                    labels = dlg.locator("label")
                    cb_count = labels.count()
                    if cb_count > 0:
                        matches: List[Tuple[str, Locator]] = []
                        for i in range(cb_count):
                            lbl = labels.nth(i)
                            try:
                                if not lbl.is_visible() or lbl.locator('input[type="checkbox"]').count() == 0:
                                    continue
                                lbl_txt = normalize_text(lbl.inner_text())
                                if not lbl_txt:
                                    continue
                                has_any_code = UNIT_CODE_REGEX.search(lbl_txt) is not None
                                if has_any_code:
                                    matched = contains_exact_unit_code(lbl_txt, unit.unit_code)
                                else:
                                    matched = unit_names_match(unit.excel_meta.unit_name, lbl_txt)
                                if not matched and is_upper_tier:
                                    matched = self._upper_row_matches_commune(lbl_txt, unit)
                                if matched:
                                    matches.append((lbl_txt, lbl))
                            except Exception:
                                continue

                        if len(matches) > 1:
                            # Narrow by tighter full normalized name match
                            full_norm = normalize_vn_tone_and_abbrevs(unit.excel_meta.unit_name)
                            narrow = [
                                m for m in matches
                                if full_norm and full_norm in normalize_vn_tone_and_abbrevs(m[0])
                            ]
                            if len(narrow) == 1:
                                matches = narrow
                            elif is_upper_tier:
                                matches = self._narrow_upper_matches_by_group(matches, unit)

                        if len(matches) == 0:
                            raise AutomationError(
                                f"Không tìm thấy đơn vị/gói '{unit.unit_code} - {unit.excel_meta.unit_name}' "
                                f"trong danh sách gói con của hộp thoại 'Trả gói con xuống cấp dưới'.",
                                step=step,
                            )
                        if len(matches) > 1:
                            ambig = "; ".join(m[0][:80] for m in matches[:4])
                            raise AutomationError(
                                f"Có {len(matches)} gói con trùng khớp '{unit.excel_meta.unit_name}' trong hộp thoại trả gói con: {ambig}. Dừng để tránh trả nhầm!",
                                step=step,
                            )

                        matched_txt, matched_lbl = matches[0]
                        cb = matched_lbl.locator('input[type="checkbox"]').first
                        try:
                            matched_lbl.scroll_into_view_if_needed()
                        except Exception:
                            pass
                        if not cb.is_checked():
                            cb.check()
                            time.sleep(0.3)
                        if not cb.is_checked():
                            matched_lbl.click()
                            time.sleep(0.3)
                        if not cb.is_checked():
                            raise AutomationError(
                                f"Không thể tích chọn checkbox gói con '{matched_txt[:100]}'.",
                                step=step,
                            )
                        self.logger.info(f"[{tag}] Đã chọn đúng gói con để trả xuống: '{matched_txt[:110]}'")

                self._submit_return_dialog(step)

        # Verify status actually changed on /hang-cho-phe-duyet
        deadline = time.monotonic() + self.config.action_timeout_sec
        confirmed = False
        while time.monotonic() < deadline:
            self._goto_route("/hang-cho-phe-duyet", step, wait_selector="table tbody tr")
            if is_upper_tier:
                refreshed, _ = self._find_upper_row_on_approval_queue(unit, step=step, timeout_sec=12.0)
            else:
                refreshed = self._find_unit_tr_on_approval_queue(unit.unit_code, unit_name=unit.excel_meta.unit_name)
            if refreshed is not None:
                r_low = normalize_text(refreshed.inner_text()).lower()
                if any(m in r_low for m in already_returned_markers) or "chờ phê duyệt" not in r_low:
                    if "đã phê duyệt" not in r_low:
                        confirmed = True
                        break
            time.sleep(1.0)

        if not confirmed:
            raise AutomationError(
                f"Đã xác nhận trả lại hồ sơ/gói '{unit.unit_code}' ({tag}) nhưng trạng thái trên giao diện chưa đổi sang đã trả lại.",
                step=step,
            )

        self.logger.info(f"[{tag}] Đã xác nhận trả lại hồ sơ/gói '{unit.unit_code}' ({ui_version or 'OK'}) thành công.")
        return {
            "already_returned": False,
            "profile_version": ui_version,
            "status_return": f"Đã trả lại thành công ({ui_version})" if ui_version else "Đã trả lại thành công",
        }

    def _find_modal_confirm_button(self, labels: List[str], timeout_ms: int = 8000) -> Optional[Locator]:
        """Find confirmation button inside an open modal (supports both [role='dialog'] and Tailwind fixed overlays)."""
        candidates: List[str] = []
        for container in ('[role="dialog"]', '.fixed', '[class*="modal"]', '[class*="dialog"]'):
            for lbl in labels:
                candidates.append(f'{container} button:has-text("{lbl}")')
        deadline = time.monotonic() + (timeout_ms / 1000.0)
        while time.monotonic() <= deadline:
            for sel in candidates:
                try:
                    loc = self.page.locator(sel)
                    cnt = loc.count()
                    # Prefer the last visible matching button (topmost modal layer)
                    for idx in range(cnt - 1, -1, -1):
                        btn = loc.nth(idx)
                        if btn.is_visible() and not btn.is_disabled():
                            return btn
                except Exception:
                    continue
            time.sleep(0.25)
        return None

    def _find_group_card_and_table(self, group: PackagingGroup) -> Tuple[Optional[Locator], Optional[Locator]]:
        """Locate the exact group card container (Nhóm A: HĐND+UBND or Nhóm B: Đảng+MTTQ) and its <table>."""
        tables = self.page.locator("table")
        target_table: Optional[Locator] = None
        for idx in range(tables.count()):
            t = tables.nth(idx)
            try:
                if not t.is_visible():
                    continue
                txt = normalize_text(t.inner_text())
                codes = [m.group(0).upper() for m in UNIT_CODE_IN_ROW_REGEX.finditer(txt)]
                if not codes:
                    continue
                is_group_b = any(c.startswith(("Đ-", "D-", "MT-")) for c in codes)
                is_group_a = any(c.startswith(("CP-", "QH-")) for c in codes)
                if group == PackagingGroup.HDND_UBND and is_group_a:
                    target_table = t
                    break
                if group == PackagingGroup.DANG_MTTQ and is_group_b:
                    target_table = t
                    break
            except Exception:
                continue

        if target_table is None:
            return None, None

        # Walk up from target_table to find the enclosing group card (contains the group title or packaging footer)
        card: Optional[Locator] = None
        group_markers = (
            ("nhóm a", "hđnd + ubnd", "đóng gói & giao nộp")
            if group == PackagingGroup.HDND_UBND
            else ("nhóm b", "đảng ủy + mttq", "đóng gói & giao nộp")
        )
        for depth in range(1, 16):
            xpath = "xpath=" + "/".join([".."] * depth)
            try:
                anc = target_table.locator(xpath)
                if anc.count() == 0:
                    break
                # Stop before enclosing BOTH group tables together!
                if anc.locator("table").count() > 1:
                    break
                atxt = normalize_text(anc.inner_text()).lower()
                if any(m in atxt for m in group_markers):
                    card = anc
            except Exception:
                break
        return card, target_table

    def _expand_group_table_page_size(self, group_card: Optional[Locator]) -> None:
        """If the group card has a 'Số dòng mỗi trang' dropdown (default 20) and >20 rows, expand to max page size."""
        if group_card is None:
            return
        try:
            card_txt = normalize_text(group_card.inner_text())
            m_tot = re.search(r"tổng số\s+(\d[\d.,]*)\s+bản ghi", card_txt, re.IGNORECASE)
            if m_tot and int(re.sub(r"[^\d]", "", m_tot.group(1))) <= 20:
                return
            # Try native <select> or Ant/custom combobox inside group_card
            sel_el = group_card.locator("select").first
            if sel_el.count() > 0 and sel_el.is_visible():
                opts = sel_el.locator("option")
                best_val = ""
                best_num = 0
                for i in range(opts.count()):
                    v = (opts.nth(i).get_attribute("value") or opts.nth(i).inner_text() or "").strip()
                    digits = re.findall(r"\d+", v)
                    if digits and int(digits[0]) > best_num:
                        best_num = int(digits[0])
                        best_val = v
                if best_val and best_num > 20:
                    sel_el.select_option(value=best_val)
                    self._wait_network_idle(10)
                    time.sleep(0.5)
                    return

            # Custom dropdown button displaying current page size (e.g. button/combobox showing '20')
            pg_btn = group_card.locator('button:has-text("20"), [role="combobox"]:has-text("20")').last
            if pg_btn.count() > 0 and pg_btn.is_visible():
                pg_btn.click()
                time.sleep(0.4)
                for big in ("100", "50"):
                    opt = self._find_first_visible(
                        [
                            f'[role="option"]:has-text("{big}")',
                            f'.ant-select-item-option:has-text("{big}")',
                            f'li:has-text("{big}")',
                            f'button:has-text("{big}")',
                        ],
                        timeout_ms=1200,
                    )
                    if opt is not None:
                        opt.click()
                        self._wait_network_idle(10)
                        time.sleep(0.5)
                        return
                try:
                    self.page.keyboard.press("Escape")
                except Exception:
                    pass
        except Exception as exc:
            self.logger.debug(f"[Web] Không đổi được Số dòng mỗi trang ({exc}).")

    def _confirm_optional_dialog(self, confirm_labels: List[str], fill_reason: bool = False) -> bool:
        """If clicking a button opened a confirmation modal/dialog, fill optional reason & click confirm."""
        time.sleep(0.5)
        if fill_reason:
            rbox = self._find_first_visible(selector_list(self.selectors, "web", "common", "reason_textarea"), timeout_ms=2000)
            if rbox is not None:
                rbox.fill(self.config.return_reason)
                time.sleep(0.25)
        cbtn = self._find_modal_confirm_button(confirm_labels, timeout_ms=3500)
        if cbtn is not None:
            cbtn.click()
            self._wait_network_idle(12)
            time.sleep(0.8)
            return True
        self._wait_network_idle(8)
        time.sleep(0.6)
        return False

    def _try_cancel_and_return_on_approval_queue(
        self,
        unit: UnitInput,
        row: Locator,
        group: PackagingGroup,
        step: str,
        tag: str,
    ) -> bool:
        """Handle live VTVL states on /hang-cho-phe-duyet when /tra-lai-phe-duyet is empty:
          1. Group card has 'Hủy giao nộp' (commune submitted package to TP, TP hasn't approved/returned yet)
             -> click 'Hủy giao nộp' -> confirm -> reload row.
          2. Row has 'Hủy phê duyệt' / 'Hủy duyệt' (unit approved, package open at commune)
             -> click 'Hủy phê duyệt' -> confirm -> wait for 'Trả lại' button -> click 'Trả lại' & submit reason!
        Returns True iff return dialog was successfully submitted via this pathway.
        """
        def _find_row_cancel_btn(r_loc: Locator) -> Optional[Locator]:
            for lbl in ("Hủy phê duyệt", "Hủy duyệt", "Hủy giao nộp"):
                b = r_loc.locator(f'button:has-text("{lbl}")').first
                try:
                    if b.count() > 0:
                        b.scroll_into_view_if_needed()
                        if b.is_visible() and not b.is_disabled():
                            return b
                except Exception:
                    continue
            return None

        cancel_row_btn = _find_row_cancel_btn(row)

        # Pathway C2: If no row-level 'Hủy phê duyệt' yet, check the group card for 'Hủy giao nộp'
        if cancel_row_btn is None and group in (PackagingGroup.HDND_UBND, PackagingGroup.DANG_MTTQ):
            group_card, _ = self._find_group_card_and_table(group)
            if group_card is not None:
                cancel_pkg_btn = None
                for lbl in ("Hủy giao nộp", "Hủy nộp gói", "Hủy đóng gói"):
                    cand = group_card.locator(f'button:has-text("{lbl}")').first
                    try:
                        if cand.count() > 0:
                            cand.scroll_into_view_if_needed()
                            if cand.is_visible() and not cand.is_disabled():
                                cancel_pkg_btn = cand
                                break
                    except Exception:
                        continue
                if cancel_pkg_btn is not None:
                    btn_name = normalize_text(cancel_pkg_btn.inner_text())
                    self.logger.info(
                        f"[{tag}] Gói {PACKAGING_GROUP_LABELS[group]} đã giao nộp nhưng chưa khóa -> "
                        f"bấm '{btn_name}' ngay trên Hàng chờ phê duyệt..."
                    )
                    cancel_pkg_btn.click()
                    self._confirm_optional_dialog(
                        ["Hủy giao nộp", "Hủy nộp", "Xác nhận hủy", "Xác nhận", "Đồng ý"],
                        fill_reason=True,
                    )
                    # Wait for row to refresh and expose either 'Hủy phê duyệt' or 'Trả lại'
                    wait_end = time.monotonic() + min(25.0, float(self.config.action_timeout_sec))
                    while time.monotonic() < wait_end:
                        refreshed_row = self._find_unit_tr_on_approval_queue(
                            unit.unit_code, unit_name=unit.excel_meta.unit_name, timeout_sec=8.0
                        )
                        if refreshed_row is not None:
                            row = refreshed_row
                            ret_now = row.locator('button:has-text("Trả lại")').first
                            if ret_now.count() > 0 and ret_now.is_visible() and not ret_now.is_disabled():
                                self.logger.info(f"[{tag}] Sau 'Hủy giao nộp' đã hiện nút 'Trả lại' -> bấm 'Trả lại'...")
                                ret_now.click()
                                time.sleep(0.5)
                                self._submit_return_dialog(step)
                                return True
                            cancel_row_btn = _find_row_cancel_btn(row)
                            if cancel_row_btn is not None:
                                break
                        time.sleep(0.8)

        # Pathway C1: Row has 'Hủy phê duyệt' -> cancel approval -> wait for 'Trả lại' -> submit return
        if cancel_row_btn is None:
            return False

        cancel_lbl = normalize_text(cancel_row_btn.inner_text())
        self.logger.info(
            f"[{tag}] '{unit.unit_code}' đang 'Đã phê duyệt' và có sẵn nút '{cancel_lbl}' -> "
            f"bấm '{cancel_lbl}' để chuyển về 'Chờ phê duyệt'..."
        )
        cancel_row_btn.click()
        self._confirm_optional_dialog(
            ["Hủy phê duyệt", "Hủy duyệt", "Xác nhận hủy", "Xác nhận", "Đồng ý"],
            fill_reason=True,
        )

        # Wait for the row to flip to 'Chờ phê duyệt' with a visible enabled 'Trả lại' button
        wait_end = time.monotonic() + min(30.0, float(self.config.action_timeout_sec))
        while time.monotonic() < wait_end:
            refreshed = self._find_unit_tr_on_approval_queue(
                unit.unit_code, unit_name=unit.excel_meta.unit_name, timeout_sec=8.0
            )
            if refreshed is not None:
                ret_btn = refreshed.locator('button:has-text("Trả lại")').first
                try:
                    if ret_btn.count() > 0:
                        ret_btn.scroll_into_view_if_needed()
                        if ret_btn.is_visible() and not ret_btn.is_disabled():
                            self.logger.info(
                                f"[{tag}] Đã hủy phê duyệt '{unit.unit_code}' thành công -> bấm 'Trả lại' về đơn vị..."
                            )
                            ret_btn.click()
                            time.sleep(0.5)
                            self._submit_return_dialog(step)
                            return True
                except Exception:
                    pass
            time.sleep(0.8)

        raise AutomationError(
            f"Đã bấm '{cancel_lbl}' cho '{unit.unit_code}' nhưng sau khi chờ vẫn chưa hiện nút 'Trả lại' trên Hàng chờ phê duyệt.",
            step=step,
        )

    def _submit_return_dialog(self, step: str) -> None:
        reason_box = self._find_first_visible(selector_list(self.selectors, "web", "common", "reason_textarea"), timeout_ms=8000)
        if not reason_box:
            raise AutomationError("Không xuất hiện hộp thoại nhập lý do trả lại hồ sơ.", step=step)
        reason_box.fill(self.config.return_reason)
        time.sleep(0.3)

        confirm_btn = self._find_modal_confirm_button(
            ["Trả gói con đã chọn", "Xác nhận trả lại", "Trả lại gói", "Trả lại", "Xác nhận", "Gửi"],
            timeout_ms=8000,
        )
        if not confirm_btn:
            raise AutomationError("Không tìm thấy nút xác nhận trong hộp thoại trả lại.", step=step)
        confirm_btn.click()
        self._wait_network_idle(15)
        time.sleep(0.8)

    # ------------------------------------------------------------------
    # STEP 9: Approve unit profile on Web (Secretary account)
    # ------------------------------------------------------------------
    def step9_approve_profile(self, unit: UnitInput, expected_version: str = "") -> Dict[str, Any]:
        step = WorkflowStep.STEP_9_WEB_APPROVE.value
        self.ensure_logged_in(unit.secretary_creds, step=step)

        # After Desktop Step 8 submits, server backend takes ~5-90s (especially for 3,300+ row MTTQ files)
        # to finish ingesting and flip the Web row from 'Đã trả xuống' -> 'Chờ phê duyệt' with 'Phê duyệt' button!
        wait_deadline = time.monotonic() + max(150, int(self.config.action_timeout_sec))
        row: Optional[Locator] = None
        row_text = ""
        ui_version = ""
        approve_btn: Optional[Locator] = None
        logged_wait = False

        while time.monotonic() < wait_deadline:
            self._goto_route("/hang-cho-phe-duyet", step, wait_selector="table tbody tr")
            row = self._find_unit_tr_on_approval_queue(unit.unit_code, unit_name=unit.excel_meta.unit_name)
            if row is None:
                raise AutomationError(
                    f"Không tìm thấy đơn vị '{unit.unit_code}' ({unit.excel_meta.unit_name}) trong 'Hàng chờ phê duyệt'.",
                    step=step,
                )

            row_text = normalize_text(row.inner_text())
            if not contains_exact_unit_code(row_text, unit.unit_code) or not unit_names_match(unit.excel_meta.unit_name, row_text):
                raise AutomationError(
                    f"Thông tin đơn vị trong Hàng chờ phê duyệt không khớp '{unit.unit_code} - {unit.excel_meta.unit_name}': {row_text[:200]}",
                    step=step,
                )

            ui_version = self._extract_version(row_text)
            if "đã phê duyệt" in row_text.lower():
                # Only accept already-approved if version is >= expected_version
                ver_ok = True
                if expected_version and ui_version:
                    try:
                        if int(ui_version.lstrip("Vv")) < int(expected_version.lstrip("Vv")):
                            ver_ok = False
                    except ValueError:
                        pass
                if ver_ok:
                    self.logger.info(f"[Bước 9] Đơn vị '{unit.unit_code}' ({ui_version}) đã ở trạng thái 'Đã phê duyệt'.")
                    return {"profile_version": ui_version or expected_version, "status_approve": "Đã phê duyệt"}

            cand_btn = row.locator('button:has-text("Phê duyệt")').first
            if cand_btn.count() > 0:
                try:
                    cand_btn.scroll_into_view_if_needed()
                except Exception:
                    pass
                if cand_btn.is_visible() and not cand_btn.is_disabled():
                    approve_btn = cand_btn
                    break

            if not logged_wait:
                self.logger.info(
                    f"[Bước 9] Hồ sơ '{unit.unit_code}' đang chờ máy chủ xử lý chuyển sang 'Chờ phê duyệt' "
                    f"(hiện tại: '{row_text[:90]}') -> tự động làm mới..."
                )
                logged_wait = True
            time.sleep(3.0)
            try:
                self.page.reload(wait_until="domcontentloaded")
                self._wait_network_idle(10)
            except Exception:
                pass

        # Verify ui_version is >= expected_version if both are numeric V-versions
        if expected_version and ui_version:
            try:
                exp_n = int(expected_version.lstrip("Vv"))
                ui_n = int(ui_version.lstrip("Vv"))
                if ui_n < exp_n:
                    raise AutomationError(
                        f"Phiên bản hồ sơ trên Hàng chờ phê duyệt ({ui_version}) CŨ HƠN phiên bản vừa nộp ({expected_version}).",
                        step=step,
                    )
            except ValueError:
                pass

        if approve_btn is None:
            raise AutomationError(
                f"Không thấy nút 'Phê duyệt' tại dòng của đơn vị '{unit.unit_code}' sau khi chờ máy chủ cập nhật "
                f"(trạng thái hiện tại: '{row_text[:100]}').",
                step=step,
            )

        self.logger.info(f"[Bước 9] Tìm thấy '{unit.unit_code}' ({ui_version}) ở trạng thái 'Chờ phê duyệt' -> bấm 'Phê duyệt'...")
        approve_btn.click()
        time.sleep(0.8)

        confirm_btn = self._find_modal_confirm_button(
            ["Xác nhận phê duyệt", "Phê duyệt gói", "Phê duyệt", "Xác nhận", "Đồng ý"],
            timeout_ms=6000,
        )
        if confirm_btn:
            confirm_btn.click()

        deadline = time.monotonic() + self.config.action_timeout_sec
        approved = False
        while time.monotonic() < deadline:
            self._wait_network_idle(6)
            refreshed = self._find_unit_tr_on_approval_queue(unit.unit_code, unit_name=unit.excel_meta.unit_name)
            if refreshed is not None and "đã phê duyệt" in normalize_text(refreshed.inner_text()).lower():
                approved = True
                break
            time.sleep(0.8)

        if not approved:
            raise AutomationError(
                f"Đã bấm phê duyệt cho '{unit.unit_code}' nhưng trạng thái chưa chuyển sang 'Đã phê duyệt'.",
                step=step,
            )

        self.logger.info(f"[Bước 9] Đã phê duyệt thành công đơn vị '{unit.unit_code}' ({ui_version}).")
        return {
            "profile_version": ui_version or expected_version,
            "status_approve": "Đã phê duyệt",
        }

    # ------------------------------------------------------------------
    # STEP 10: Check group completeness (independent 2 groups) & Package
    # ------------------------------------------------------------------
    def _parse_group_card_kpi(self, group_card: Optional[Locator]) -> Tuple[Optional[int], Optional[int], Optional[int]]:
        """Parse KPI summary badges inside a group card: ('Đã tạo X/Y', 'Đã duyệt A', 'Chờ xử lý P').
        Returns (approved_kpi, created_kpi, pending_kpi) or (None, None, None) if not present.
        """
        if group_card is None:
            return None, None, None
        try:
            txt = normalize_text(group_card.inner_text())
            m_created = re.search(r"đã tạo\s+(\d[\d.,]*)\s*/\s*\d[\d.,]*", txt, re.IGNORECASE)
            m_approved = re.search(r"đã duyệt\s+(\d[\d.,]*)", txt, re.IGNORECASE)
            m_pending = re.search(r"chờ xử lý\s+(\d[\d.,]*)", txt, re.IGNORECASE)
            created_v = int(re.sub(r"[^\d]", "", m_created.group(1))) if m_created else None
            approved_v = int(re.sub(r"[^\d]", "", m_approved.group(1))) if m_approved else None
            pending_v = int(re.sub(r"[^\d]", "", m_pending.group(1))) if m_pending else None
            return approved_v, created_v, pending_v
        except Exception:
            return None, None, None

    def _inspect_group_approval_counts(self, group: PackagingGroup) -> Tuple[int, int, List[str], str]:
        """Parse the exact group table (Nhóm A: HĐND+UBND or Nhóm B: Đảng+MTTQ) on /hang-cho-phe-duyet.
        Per live portal rule: 'Chỉ tính đơn vị đã tạo hồ sơ vào mẫu số' (exclude 'Chưa tạo').
        Expands page size (>20 rows) and cross-checks KPI cards so multi-page communes NEVER miscount!
        Returns (approved_count, total_created_count, unapproved_labels, commune_name).
        """
        self._clear_search_inputs()
        self._wait_for_approval_queue_loaded(timeout_sec=20.0)
        raw_body = self._safe_body_text()
        m_comm = re.search(
            r"(?:Xã|Phường|Thị trấn|Đặc khu)\s+[^\n,|–-]+",
            raw_body,
            re.IGNORECASE,
        )
        commune_name = normalize_text(m_comm.group(0)) if m_comm else ""

        group_card, target_table = self._find_group_card_and_table(group)
        if target_table is None:
            raise AutomationError(
                f"Không tìm thấy bảng danh sách đơn vị của {PACKAGING_GROUP_LABELS[group]} trên Hàng chờ phê duyệt.",
                step=WorkflowStep.STEP_10_WEB_PACKAGE.value,
            )

        self._expand_group_table_page_size(group_card)
        group_card, target_table = self._find_group_card_and_table(group)
        assert target_table is not None

        rows = target_table.locator("tbody tr")
        total_created = 0
        approved = 0
        unapproved: List[str] = []

        for i in range(rows.count()):
            r = rows.nth(i)
            if not r.is_visible():
                continue
            rtxt = normalize_text(r.inner_text())
            low = rtxt.lower()
            if not rtxt or "chưa tạo" in low:
                continue
            total_created += 1
            if "đã phê duyệt" in low:
                approved += 1
            else:
                unapproved.append(rtxt[:80])

        # Cross-check with authoritative server KPI badges (prevents missing unapproved units on Page 2!)
        kpi_app, kpi_created, kpi_pending = self._parse_group_card_kpi(group_card)
        if kpi_created is not None and kpi_app is not None and kpi_created >= total_created:
            if kpi_pending is not None and kpi_pending > 0 and approved >= total_created:
                unapproved.append(f"(Còn {kpi_pending} đơn vị đang chờ xử lý theo KPI toàn nhóm)")
            approved = min(approved, kpi_app) if kpi_created == total_created else kpi_app
            total_created = kpi_created

        return approved, total_created, unapproved, commune_name

    def _select_all_approved_checkboxes_in_group(self, group: PackagingGroup, step: str) -> int:
        """Cách 2 on /hang-cho-phe-duyet: tick ALL approved child profile checkboxes inside `group`'s table."""
        group_card, target_table = self._find_group_card_and_table(group)
        if target_table is None:
            raise AutomationError(
                f"Không tìm thấy bảng {PACKAGING_GROUP_LABELS[group]} trên Hàng chờ phê duyệt để tick chọn hồ sơ con.",
                step=step,
            )

        self._expand_group_table_page_size(group_card)
        group_card, target_table = self._find_group_card_and_table(group)
        assert target_table is not None

        # 1. Tick header select-all checkbox if visible & enabled
        hdr_cb = target_table.locator('thead input[type="checkbox"]').first
        if hdr_cb.count() > 0:
            try:
                hdr_cb.scroll_into_view_if_needed()
                if hdr_cb.is_visible() and not hdr_cb.is_disabled() and not hdr_cb.is_checked():
                    hdr_cb.check(force=True)
                    time.sleep(0.35)
            except Exception:
                try:
                    hdr_cb.click(force=True)
                    time.sleep(0.35)
                except Exception:
                    pass

        # 2. Verify & individually tick every approved row's checkbox so none are missed
        checked_total = 0
        rows = target_table.locator("tbody tr")
        for i in range(rows.count()):
            r = rows.nth(i)
            try:
                if not r.is_visible():
                    continue
                rtxt = normalize_text(r.inner_text()).lower()
                if "chưa tạo" in rtxt or "đã phê duyệt" not in rtxt:
                    continue
                cb = r.locator('input[type="checkbox"]').first
                if cb.count() == 0 or not cb.is_visible() or cb.is_disabled():
                    continue
                cb.scroll_into_view_if_needed()
                if not cb.is_checked():
                    try:
                        cb.check(force=True)
                    except Exception:
                        cb.click(force=True)
                    time.sleep(0.12)
                if cb.is_checked():
                    checked_total += 1
            except Exception:
                continue

        self.logger.info(
            f"[Bước 10 · Cách 2] Đã tick chọn {checked_total} hồ sơ con đã phê duyệt trong bảng {PACKAGING_GROUP_LABELS[group]}."
        )
        return checked_total

    def step10_check_and_package(self, unit: UnitInput) -> Dict[str, Any]:
        """Step 10: Independently check the unit's group (Nhóm A or Nhóm B) on /hang-cho-phe-duyet.
        Package ONLY when 100% of created unit profiles in THAT group are `Đã phê duyệt`:
          - Cách 1: If a returned package exists at /tra-lai-phe-duyet -> 'Xem gói' -> 'Giao nộp lại cả gói'.
          - Cách 2: Otherwise on /hang-cho-phe-duyet -> tick ALL approved child checkboxes in THAT group's
                    table -> click THAT group card's 'Đóng gói & giao nộp' -> confirm!
        """
        step = WorkflowStep.STEP_10_WEB_PACKAGE.value
        self.ensure_logged_in(unit.secretary_creds, step=step)
        self._goto_route("/hang-cho-phe-duyet", step, wait_selector="table tbody tr")

        row = self._find_unit_tr_on_approval_queue(unit.unit_code, unit_name=unit.excel_meta.unit_name)
        row_ctx = normalize_text(row.inner_text()) if row else ""
        group = self._classify_packaging_group(unit.unit_code, unit.excel_meta.unit_name, row_ctx)
        if group == PackagingGroup.UNKNOWN:
            raise AutomationError(
                f"Không xác định được đơn vị '{unit.unit_code}' thuộc Nhóm A (HĐND+UBND) hay Nhóm B (Đảng+MTTQ).",
                step=step,
            )

        approved_cnt, total_created, unapproved_list, commune_name = self._inspect_group_approval_counts(group)
        if total_created == 0:
            raise AutomationError(
                f"Bảng {PACKAGING_GROUP_LABELS[group]} không có đơn vị nào đã tạo hồ sơ để kiểm tra đóng gói.",
                step=step,
            )

        if approved_cnt < total_created:
            msg = (
                f"Chưa đủ đơn vị {PACKAGING_GROUP_LABELS[group]} "
                f"({approved_cnt}/{total_created} hồ sơ đã duyệt) — không đóng gói."
            )
            self.logger.info(f"[Bước 10] {msg} Còn thiếu: {unapproved_list[:5]}")
            return {
                "packaged": False,
                "commune_name": commune_name,
                "packaging_group": group.value,
                "approved_count": approved_cnt,
                "total_count": total_created,
                "status_package": msg,
            }

        # 100% of created units in THIS group are approved -> Try Cách 1 (/tra-lai-phe-duyet) first
        self.logger.info(
            f"[Bước 10] Đã đủ {approved_cnt}/{total_created} đơn vị cho {PACKAGING_GROUP_LABELS[group]}! "
            f"Kiểm tra 'Gói hồ sơ bị trả lại' (Cách 1), nếu không có sẽ đóng gói tại 'Hàng chờ phê duyệt' (Cách 2)..."
        )
        self._goto_route("/tra-lai-phe-duyet", step, wait_selector="table tbody tr")

        pkg_kw = "ubnd" if group == PackagingGroup.HDND_UBND else "đảng"
        pkg_row = self.page.locator(f'table tbody tr:has-text("{pkg_kw}")').first
        if pkg_row.count() > 0 and pkg_row.is_visible():
            vbtn = pkg_row.locator('button:has-text("Xem gói")').first
            if vbtn.count() > 0 and vbtn.is_visible():
                vbtn.click()
                self._wait_network_idle(10)

        pkg_btn = self._find_first_visible(
            [
                'button:has-text("Giao nộp lại cả gói")',
                'button:has-text("Đóng gói và giao nộp lại")',
                'button:has-text("Đóng gói và gửi lên cấp trên")',
            ],
            timeout_ms=5000,
        )
        used_method_2 = False

        # Cách 2: No returned package on /tra-lai-phe-duyet -> go to /hang-cho-phe-duyet,
        # tick ALL approved child checkboxes in THAT group's table, then click THAT card's 'Đóng gói & giao nộp'!
        if not pkg_btn or pkg_btn.is_disabled():
            used_method_2 = True
            self._goto_route("/hang-cho-phe-duyet", step, wait_selector="table tbody tr")
            checked_cnt = self._select_all_approved_checkboxes_in_group(group, step=step)

            group_card, _ = self._find_group_card_and_table(group)
            pkg_btn = None
            if group_card is not None:
                cand_card_btn = group_card.locator('button:has-text("Đóng gói & giao nộp")').first
                if cand_card_btn.count() > 0:
                    pkg_btn = cand_card_btn
            if pkg_btn is None:
                all_pkg_btns = self.page.locator('button:has-text("Đóng gói & giao nộp")')
                idx = 0 if group == PackagingGroup.HDND_UBND else 1
                if all_pkg_btns.count() > idx:
                    pkg_btn = all_pkg_btns.nth(idx)
                elif all_pkg_btns.count() > 0:
                    pkg_btn = all_pkg_btns.first

            if checked_cnt == 0:
                # Live portal keeps the red 'Đóng gói & giao nộp' button visually enabled even when
                # the branch ALREADY has a submitted package ('Nhánh có 1 gói đã giao nộp, đang chờ cấp trên xử lý')
                # and all child checkboxes are disabled -> recognize already-submitted state cleanly!
                card_low = normalize_text(group_card.inner_text()).lower() if group_card is not None else self._safe_body_text().lower()
                if any(
                    m in card_low
                    for m in (
                        "nhánh có 1 gói đã giao nộp",
                        "gói đã giao nộp, đang chờ cấp trên xử lý",
                        "trạng thái: chờ phê duyệt",
                        "trạng thái: đã phê duyệt",
                        "đã giao nộp lại nguyên gói",
                        "chờ cấp trên phê duyệt",
                        "đã gửi lên cấp trên",
                    )
                ) and "bị trả lại" not in card_low:
                    msg = f"Gói {PACKAGING_GROUP_LABELS[group]} ({approved_cnt}/{total_created}) đã được đóng gói & gửi lên cấp trên từ trước."
                    self.logger.info(f"[Bước 10] {msg}")
                    return {
                        "packaged": True,
                        "commune_name": commune_name,
                        "packaging_group": group.value,
                        "approved_count": approved_cnt,
                        "total_count": total_created,
                        "status_package": msg,
                    }
                raise AutomationError(
                    f"Đã đủ {approved_cnt}/{total_created} đơn vị {PACKAGING_GROUP_LABELS[group]} nhưng không tick chọn được "
                    f"checkbox hồ sơ con nào trên Hàng chờ phê duyệt (có thể gói đã nộp và đang chờ cấp trên duyệt).",
                    step=step,
                )

        if not pkg_btn or not pkg_btn.is_visible() or pkg_btn.is_disabled():
            body_pkg_low = self._safe_body_text().lower()
            if any(
                m in body_pkg_low
                for m in (
                    "trạng thái: chờ phê duyệt",
                    "trạng thái: đã phê duyệt",
                    "đã giao nộp lại nguyên gói",
                    "chờ cấp trên phê duyệt",
                    "đã gửi lên cấp trên",
                )
            ) and "bị trả lại" not in body_pkg_low:
                msg = f"Gói {PACKAGING_GROUP_LABELS[group]} ({approved_cnt}/{total_created}) đã được đóng gói & gửi lên cấp trên từ trước."
                self.logger.info(f"[Bước 10] {msg}")
                return {
                    "packaged": True,
                    "commune_name": commune_name,
                    "packaging_group": group.value,
                    "approved_count": approved_cnt,
                    "total_count": total_created,
                    "status_package": msg,
                }
            raise AutomationError(
                f"Đã đủ {approved_cnt}/{total_created} đơn vị nhưng nút Đóng gói/Giao nộp chưa khả dụng.",
                step=step,
            )

        try:
            pkg_btn.scroll_into_view_if_needed()
        except Exception:
            pass
        pkg_btn.click()
        time.sleep(0.8)

        exp_box = self._find_first_visible(selector_list(self.selectors, "web", "common", "reason_textarea"), timeout_ms=3500)
        if exp_box:
            exp_box.fill(self.config.explanation_text)
            time.sleep(0.3)

        confirm_btn = self._find_modal_confirm_button(
            [
                "Đóng gói & giao nộp",
                "Đóng gói và giao nộp",
                "Giao nộp lại cả gói",
                "Giao nộp lại",
                "Giao nộp gói",
                "Đóng gói",
                "Xác nhận",
                "Đồng ý",
                "Gửi",
            ],
            timeout_ms=8000,
        )
        if confirm_btn is not None:
            confirm_btn.click()
        else:
            # In Cách 2, clicking 'Đóng gói & giao nộp' may submit directly without a second confirm dialog
            # — verify whether success/submitted status already appeared before raising an error!
            self._wait_network_idle(6)
            cur_low = self._safe_body_text().lower()
            if not any(
                m in cur_low
                for m in (
                    "đã đóng gói và giao nộp",
                    "đóng gói thành công",
                    "giao nộp thành công",
                    "đã giao nộp gói",
                    "trạng thái: chờ phê duyệt",
                    "hủy giao nộp",
                )
            ):
                raise AutomationError("Không tìm thấy nút xác nhận đóng gói/giao nộp trong hộp thoại.", step=step)

        deadline = time.monotonic() + self.config.action_timeout_sec
        sent_ok = False
        while time.monotonic() < deadline:
            self._wait_network_idle(6)
            body_low = self._safe_body_text().lower()
            if any(
                m in body_low
                for m in [
                    "đã giao nộp lại nguyên gói",
                    "đã đóng gói và giao nộp",
                    "đóng gói thành công",
                    "đã giao nộp gói",
                    "đã giao nộp lại",
                    "giao nộp lại thành công",
                    "giao nộp thành công",
                    "không có gói nào bị cấp trên trả lại",
                    "đang chờ cấp trên xử lý",
                    "chờ cấp trên phê duyệt",
                    "đã gửi lên cấp trên",
                    "hủy giao nộp",
                ]
            ):
                sent_ok = True
                break
            # In Cách 2 on /hang-cho-phe-duyet, check if THAT group card switched to 'Chờ phê duyệt'
            if used_method_2:
                gc, _ = self._find_group_card_and_table(group)
                if gc is not None:
                    gc_low = normalize_text(gc.inner_text()).lower()
                    if "trạng thái: chờ phê duyệt" in gc_low or "hủy giao nộp" in gc_low:
                        sent_ok = True
                        break
            time.sleep(0.8)

        if not sent_ok:
            raise AutomationError(
                f"Đã bấm đóng gói {PACKAGING_GROUP_LABELS[group]} nhưng chưa xác nhận được trạng thái gửi thành công.",
                step=step,
            )

        method_tag = "Hàng chờ phê duyệt" if used_method_2 else "Gói bị trả lại"
        msg = f"Đã đóng gói & gửi lên cấp trên ({PACKAGING_GROUP_LABELS[group]}: {approved_cnt}/{total_created}, qua {method_tag})"
        self.logger.info(f"[Bước 10] {msg}")
        return {
            "packaged": True,
            "commune_name": commune_name,
            "packaging_group": group.value,
            "approved_count": approved_cnt,
            "total_count": total_created,
            "status_package": msg,
        }

    def inspect_diagnostics(self) -> Dict[str, Any]:
        self.start()
        self.page.goto(self._base_url(), wait_until="domcontentloaded", timeout=30000)
        self._wait_network_idle(10)
        return {
            "url": self.page.url,
            "title": self.page.title(),
            "has_login_form": self._is_on_login_page(),
        }
