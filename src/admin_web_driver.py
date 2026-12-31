"""Admin Portal Chrome CDP driver for /nguoi-dung (temp passwords & account resolution) and /to-chuc (org codes).

Strict safety invariants preserved from live-verified SNV_VTVL_Source_Handoff:
  - Attaches to user's already-authenticated Chrome Debug session (127.0.0.1:9222); NEVER stores admin password
    and NEVER closes user's Chrome window on detach.
  - Persist-before-close: temp password modal shows password ONLY ONCE; `on_temp_password_ready(temp_pwd)` MUST
    succeed before clicking 'Đã bàn giao, đóng'. On failure, modal stays open so nothing is ever lost.
  - 3-tier temp password extraction: .temp-pass CSS -> computed dashed border -> 'Chép' button + immediate Win32
    clipboard wipe in `finally`.
  - Virtual-scroll /to-chuc ancestor tracking with Vietnamese closed-syllable-safe ward disambiguation.
"""
from __future__ import annotations

import json
import logging
import os
import re
import subprocess
import threading
import time
import unicodedata
import urllib.request
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import urlparse

import win32clipboard
import win32con

from .models import EmergencyStopError

from .account_models import (
    AccountPrefix,
    AccountProcessStatus,
    AccountResolveResult,
    AccountRow,
    AdminWebError,
    NotLoggedInError,
    OrgInfo,
    OrgLookupResult,
    OrgLookupStatus,
    WebAccountStatus,
    WebUserRow,
    detect_prefix,
    parse_web_status,
)
from .constants import (
    DEFAULT_ADMIN_CDP_URL,
    DEFAULT_ADMIN_ORG_TREE_URL,
    DEFAULT_ADMIN_USERS_URL,
    get_app_base_dir,
)
from .logger_setup import SecretMaskingFilter, get_secret_masker, mask_password_summary

# Closed-syllable-safe Vietnamese tone rules (never corrupts 'hoàng' -> 'hòang')
_VN_TONE_RULES: Tuple[Tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"oà(?!\w)"), "òa"), (re.compile(r"oá(?!\w)"), "óa"),
    (re.compile(r"oả(?!\w)"), "ỏa"), (re.compile(r"oã(?!\w)"), "õa"), (re.compile(r"oạ(?!\w)"), "ọa"),
    (re.compile(r"oè(?!\w)"), "òe"), (re.compile(r"oé(?!\w)"), "óe"),
    (re.compile(r"oẻ(?!\w)"), "ỏe"), (re.compile(r"oẽ(?!\w)"), "õe"), (re.compile(r"oẹ(?!\w)"), "ọe"),
    (re.compile(r"uỳ(?!\w)"), "ùy"), (re.compile(r"uý(?!\w)"), "úy"),
    (re.compile(r"uỷ(?!\w)"), "ủy"), (re.compile(r"uỹ(?!\w)"), "ũy"), (re.compile(r"uỵ(?!\w)"), "ụy"),
)

_TONE_TO_NEW = (
    (re.compile(r"oà(?!\w)"), "òa"), (re.compile(r"Oà(?!\w)"), "Òa"),
    (re.compile(r"oá(?!\w)"), "óa"), (re.compile(r"Oá(?!\w)"), "Óa"),
    (re.compile(r"uỳ(?!\w)"), "ùy"), (re.compile(r"Uỳ(?!\w)"), "Ùy"),
)
_TONE_TO_OLD = (
    (re.compile(r"òa(?!\w)"), "oà"), (re.compile(r"Òa(?!\w)"), "Oà"),
    (re.compile(r"óa(?!\w)"), "oá"), (re.compile(r"Óa(?!\w)"), "Oá"),
    (re.compile(r"ùy(?!\w)"), "uỳ"), (re.compile(r"Ùy(?!\w)"), "Uỳ"),
)

_ADMIN_PREFIXES: Tuple[str, ...] = (
    "bí thư đảng ủy", "bi thu dang uy", "đảng ủy", "dang uy",
    "ủy ban nhân dân", "uy ban nhan dan", "ubnd",
    "hội đồng nhân dân", "hđnd",
    "phường", "xã", "thị trấn", "quận", "huyện", "thị xã", "thành phố", "tỉnh",
)

_UNIT_TRAILING_LEVEL_RE = re.compile(r"\s+(?:tỉnh|xã|phường|huyện|quận|tp)\s*$", re.IGNORECASE)
_UNIT_CITY_SUFFIX_RE = re.compile(r"\s*-\s*thành phố\s+hà nội.*$", re.IGNORECASE)


def _clean_text(value: Optional[str]) -> str:
    return " ".join((value or "").split()).strip()


def normalize_vn_text(text: Optional[str]) -> str:
    cleaned = unicodedata.normalize("NFC", str(text or "")).casefold()
    cleaned = cleaned.replace("–", "-").replace("—", "-")
    cleaned = " ".join(cleaned.split()).strip()
    for pat, repl in _VN_TONE_RULES:
        cleaned = pat.sub(repl, cleaned)
    return cleaned


def _clean_tree_node_label(text: str) -> str:
    cleaned = _UNIT_TRAILING_LEVEL_RE.sub("", text or "")
    cleaned = _UNIT_CITY_SUFFIX_RE.sub("", cleaned)
    return normalize_vn_text(cleaned)


def extract_ward_core(ward: Optional[str]) -> str:
    text = normalize_vn_text(ward)
    changed = True
    while changed and text:
        changed = False
        for prefix in _ADMIN_PREFIXES:
            if text.startswith(prefix + " "):
                text = text[len(prefix):].strip()
                changed = True
                break
    return text


def _contains_word_boundary(haystack: str, needle: str) -> bool:
    if not haystack or not needle:
        return False
    return re.search(r"(?<!\w)" + re.escape(needle) + r"(?!\w)", haystack) is not None


def ward_matches(
    expected_ward: str,
    parent_org: str = "",
    region: str = "",
    tree_parent_text: str = "",
) -> bool:
    ward_norm = normalize_vn_text(expected_ward)
    if not ward_norm:
        return False
    ward_core = extract_ward_core(ward_norm)
    region_head = normalize_vn_text(str(region or "").split("·", 1)[0])
    haystacks = [
        normalize_vn_text(parent_org),
        region_head,
        normalize_vn_text(region),
        _clean_tree_node_label(tree_parent_text),
    ]
    for h in haystacks:
        if not h:
            continue
        if _contains_word_boundary(h, ward_norm):
            return True
        h_core = extract_ward_core(h)
        if ward_core and h_core and h_core == ward_core:
            return True
    return False


def _norm_org_canonical(text: Optional[str]) -> str:
    """Canonical agency name for matching (expands MTTQ/UBND/HĐND and strips optional 'cơ quan'/'việt nam')."""
    t = normalize_vn_text(text)
    if not t:
        return ""
    t = re.sub(r"\bmttq\b", "mặt trận tổ quốc", t)
    t = re.sub(r"\bubnd\b", "ủy ban nhân dân", t)
    t = re.sub(r"\bh[đd]nd\b", "hội đồng nhân dân", t)
    t = re.sub(r"^cơ quan\s+", "", t)
    t = re.sub(r"\bviệt nam\b", "", t)
    t = " ".join(t.split()).strip()
    return t


def unit_name_match_score(expected_unit: str, actual_org_name: str, tree_node_text: str = "") -> int:
    exp = normalize_vn_text(expected_unit)
    if not exp:
        return 0
    act = normalize_vn_text(actual_org_name)
    node_clean = _clean_tree_node_label(tree_node_text)
    if act == exp or node_clean == exp:
        return 2
    exp_c = _norm_org_canonical(exp)
    act_c = _norm_org_canonical(act)
    node_c = _norm_org_canonical(node_clean)
    if exp_c and (act_c == exp_c or node_c == exp_c):
        return 2
    exp_no = exp[len("trường "):].strip() if exp.startswith("trường ") else exp
    act_no = act[len("trường "):].strip() if act.startswith("trường ") else act
    if exp_no and act_no and exp_no == act_no:
        return 2
    if _contains_word_boundary(act, exp) or _contains_word_boundary(exp, act):
        return 1
    if exp_c and act_c and (_contains_word_boundary(act_c, exp_c) or _contains_word_boundary(exp_c, act_c)):
        return 1
    if exp_c and node_c and (_contains_word_boundary(node_c, exp_c) or _contains_word_boundary(exp_c, node_c)):
        return 1
    if exp_no and (_contains_word_boundary(act, exp_no) or _contains_word_boundary(node_clean, exp_no)):
        return 1
    return 0


def select_best_org_match(
    unit_name: str,
    ward: str,
    candidates: List[OrgInfo],
    tree_parents: Optional[List[str]] = None,
) -> OrgLookupResult:
    valid: List[Tuple[OrgInfo, str, int, bool]] = []
    parents = tree_parents or [""] * len(candidates)
    for idx, info in enumerate(candidates):
        code = (info.org_code or "").strip()
        if not code:
            continue
        p_text = parents[idx] if idx < len(parents) else ""
        score = unit_name_match_score(unit_name, info.org_name)
        if score == 0:
            continue
        w_ok = ward_matches(ward, info.parent_org, info.region, p_text) if (ward or "").strip() else False
        valid.append((info, p_text, score, w_ok))

    by_code: Dict[str, Tuple[OrgInfo, str, int, bool]] = {}
    for item in valid:
        code = item[0].org_code.strip()
        prev = by_code.get(code)
        if prev is None or (item[3], item[2]) > (prev[3], prev[2]):
            by_code[code] = item
    deduped = list(by_code.values())

    if not deduped:
        return OrgLookupResult(
            status=OrgLookupStatus.NOT_FOUND,
            note=f"ORG_CODE_NOT_FOUND: Không tìm thấy cơ quan khớp tên '{unit_name}' trên /to-chuc",
            candidates_count=len(candidates),
        )

    ward_clean = (ward or "").strip()
    if ward_clean:
        ward_matched = [item for item in deduped if item[3]]
        if not ward_matched:
            return OrgLookupResult(
                status=OrgLookupStatus.NOT_FOUND,
                note=f"ORG_CODE_NOT_FOUND: Có {len(deduped)} đơn vị khớp '{unit_name}' nhưng khác xã/phường '{ward_clean}'",
                candidates_count=len(deduped),
            )
        pool = ward_matched
    else:
        pool = deduped

    exact = [item for item in pool if item[2] == 2]
    final_pool = exact if exact else pool
    if len(final_pool) == 1:
        best = final_pool[0][0]
        return OrgLookupResult(
            status=OrgLookupStatus.FOUND,
            org_code=best.org_code.strip(),
            org_name=best.org_name.strip(),
            parent_org=best.parent_org.strip(),
            region=best.region.strip(),
            note=f"Đã lấy Mã cơ quan {best.org_code.strip()} (Thuộc: {best.parent_org.strip() or '-'})",
            candidates_count=len(deduped),
        )

    codes_preview = ", ".join(item[0].org_code.strip() for item in final_pool[:5])
    return OrgLookupResult(
        status=OrgLookupStatus.AMBIGUOUS,
        note=f"ORG_CODE_AMBIGUOUS: Có {len(final_pool)} đơn vị trùng '{unit_name}' ({ward_clean or '-'}): {codes_preview}",
        candidates_count=len(final_pool),
    )


def _alt_tone_variants(text: str) -> List[str]:
    raw = _clean_text(text)
    if not raw:
        return []
    variants = [raw]
    new_tone, old_tone = raw, raw
    for pat, repl in _TONE_TO_NEW:
        new_tone = pat.sub(repl, new_tone)
    for pat, repl in _TONE_TO_OLD:
        old_tone = pat.sub(repl, old_tone)
    for v in (new_tone, old_tone):
        if v not in variants:
            variants.append(v)
    return variants


def _split_unit_and_ward(full_name: str) -> Tuple[str, str]:
    text = str(full_name or "").replace("–", "-").replace("—", "-")
    if " - " in text:
        left, right = text.rsplit(" - ", 1)
        return left.strip(), right.strip()
    return text.strip(), ""


def select_kekhai_account(unit_name: str, ward: str, rows: List[WebUserRow]) -> Tuple[str, str, str]:
    prefix_rows = [r for r in rows if detect_prefix(r.username) == AccountPrefix.KEKHAI]
    if not prefix_rows:
        return "NOT_FOUND", "", f"Không thấy TK kekhai cho '{unit_name}'"
    usable = [r for r in prefix_rows if r.status != WebAccountStatus.INACTIVE]
    if not usable:
        return "NOT_FOUND", "", f"Tất cả TK kekhai khớp '{unit_name}' đều Ngừng sử dụng"

    scored: List[Tuple[int, bool, WebUserRow]] = []
    for r in usable:
        unit_part, ward_part = _split_unit_and_ward(r.full_name)
        score = max(
            unit_name_match_score(unit_name, r.organization, unit_part),
            unit_name_match_score(unit_name, unit_part, r.full_name),
        )
        if score == 0:
            continue
        w_ok = ward_matches(ward, parent_org=ward_part, tree_parent_text=r.organization) if (ward or "").strip() else True
        scored.append((score, w_ok, r))

    if not scored:
        return "NOT_FOUND", "", f"Không có TK kekhai khớp tên đơn vị '{unit_name}'"

    ward_clean = (ward or "").strip()
    if ward_clean:
        ward_matched = [item for item in scored if item[1]]
        if not ward_matched:
            return "NOT_FOUND", "", f"Có {len(scored)} TK kekhai khớp '{unit_name}' nhưng khác xã/phường '{ward_clean}'"
        pool = ward_matched
    else:
        pool = scored

    exact = [item for item in pool if item[0] == 2]
    final_pool = exact if exact else pool
    unique_by_user: Dict[str, WebUserRow] = {}
    for _, _, r in final_pool:
        unique_by_user.setdefault(r.username.casefold(), r)
    unique_rows = list(unique_by_user.values())
    if len(unique_rows) == 1:
        return "FOUND", unique_rows[0].username, f"kekhai={unique_rows[0].username}"
    preview = ", ".join(r.username for r in unique_rows[:5])
    return "AMBIGUOUS", "", f"ACCOUNT_AMBIGUOUS(F): Có {len(unique_rows)} TK kekhai trùng '{unit_name}': {preview}"


def select_pheduyet_account(ward: str, rows: List[WebUserRow]) -> Tuple[str, str, str]:
    ward_clean = (ward or "").strip()
    if not ward_clean:
        return "NOT_FOUND", "", "Thiếu xã/phường (cột B) để dò TK bí thư"
    prefix_rows = [r for r in rows if detect_prefix(r.username) == AccountPrefix.PHEDUYET]
    if not prefix_rows:
        return "NOT_FOUND", "", f"Không thấy TK pheduyet cho '{ward_clean}'"
    usable = [r for r in prefix_rows if r.status != WebAccountStatus.INACTIVE]
    if not usable:
        return "NOT_FOUND", "", f"Tất cả TK pheduyet cho '{ward_clean}' đều Ngừng sử dụng"

    matched: Dict[str, WebUserRow] = {}
    for r in usable:
        if ward_matches(ward_clean, parent_org=r.organization, tree_parent_text=r.full_name):
            matched.setdefault(r.username.casefold(), r)
    unique_rows = list(matched.values())
    if len(unique_rows) == 1:
        return "FOUND", unique_rows[0].username, f"pheduyet={unique_rows[0].username}"
    if len(unique_rows) > 1:
        preview = ", ".join(r.username for r in unique_rows[:5])
        return "AMBIGUOUS", "", f"ACCOUNT_AMBIGUOUS(K): Có {len(unique_rows)} TK pheduyet trùng '{ward_clean}': {preview}"
    return "NOT_FOUND", "", f"ACCOUNT_NOT_FOUND(K): Không khớp TK pheduyet cho '{ward_clean}'"


def _extract_password_candidate(raw_text: str) -> str:
    cleaned = (raw_text or "").strip()
    if not cleaned:
        return ""
    lines = [ln.strip() for ln in cleaned.splitlines() if ln.strip()]
    if len(lines) == 1:
        return lines[0] if len(lines[0]) >= 4 else ""
    single_tokens = [ln for ln in lines if " " not in ln and len(ln) >= 4]
    return single_tokens[0] if single_tokens else ""


def _win32_clipboard_clear() -> None:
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


def _win32_clipboard_read_and_clear() -> str:
    text = ""
    try:
        for _ in range(5):
            try:
                win32clipboard.OpenClipboard()
                try:
                    if win32clipboard.IsClipboardFormatAvailable(win32con.CF_UNICODETEXT):
                        text = str(win32clipboard.GetClipboardData(win32con.CF_UNICODETEXT) or "")
                    break
                finally:
                    win32clipboard.CloseClipboard()
            except Exception:
                time.sleep(0.05)
        return text
    finally:
        _win32_clipboard_clear()


def find_system_chrome_exe() -> Optional[Path]:
    local_app = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
        Path(local_app) / "Google" / "Chrome" / "Application" / "chrome.exe" if local_app else Path(),
    ]
    for p in candidates:
        if p and str(p) and p.exists():
            return p
    return None


def check_cdp_status(cdp_url: str = DEFAULT_ADMIN_CDP_URL, timeout: float = 1.5) -> Tuple[bool, str]:
    """Non-blocking probe to see whether Admin Chrome Debug is reachable."""
    url = cdp_url.rstrip("/") + "/json/version"
    try:
        with urllib.request.urlopen(url, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            browser = str(data.get("Browser") or "Chrome").strip()
            return True, browser
    except Exception:
        return False, ""


def maximize_playwright_page(page: Any, logger: Optional[logging.Logger] = None) -> bool:
    """Force the Chrome/Edge OS window backing a Playwright Page into Windows Maximized state via CDP.

    Works reliably for fresh Playwright launches, incognito contexts, AND already-open Chrome Debug (CDP) windows.
    """
    if page is None:
        return False
    maximized = False
    cdp = None
    try:
        cdp = page.context.new_cdp_session(page)
        win_info = cdp.send("Browser.getWindowForTarget")
        win_id = win_info.get("windowId") if isinstance(win_info, dict) else None
        if win_id is not None:
            bounds = win_info.get("bounds") if isinstance(win_info.get("bounds"), dict) else {}
            if bounds.get("windowState") != "maximized":
                # If window was minimized/fullscreen, restore to normal briefly before maximizing
                if bounds.get("windowState") in ("minimized", "fullscreen"):
                    cdp.send(
                        "Browser.setWindowBounds",
                        {"windowId": win_id, "bounds": {"windowState": "normal"}},
                    )
                cdp.send(
                    "Browser.setWindowBounds",
                    {"windowId": win_id, "bounds": {"windowState": "maximized"}},
                )
            maximized = True
    except Exception as exc:
        if logger is not None:
            logger.debug("[Web] Không phóng to cửa sổ qua CDP (%s).", exc)
    finally:
        if cdp is not None:
            try:
                cdp.detach()
            except Exception:
                pass
    try:
        page.bring_to_front()
    except Exception:
        pass
    return maximized


def launch_chrome_debug(
    cdp_port: int = 9222,
    target_url: str = DEFAULT_ADMIN_USERS_URL,
    profile_dir: Optional[Path] = None,
) -> Path:
    """Launch user's installed Google Chrome with remote debugging enabled for manual Admin login."""
    chrome = find_system_chrome_exe()
    if chrome is None:
        raise FileNotFoundError(
            "Không tìm thấy Google Chrome trên máy (C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe). "
            "Vui lòng cài Google Chrome trước."
        )
    prof = (profile_dir or (get_app_base_dir() / ".chrome-debug-profile")).resolve()
    prof.mkdir(parents=True, exist_ok=True)
    subprocess.Popen(
        [
            str(chrome),
            f"--remote-debugging-port={int(cdp_port)}",
            f"--user-data-dir={prof}",
            "--no-first-run",
            "--no-default-browser-check",
            "--start-maximized",
            target_url,
        ],
        close_fds=True,
    )
    return prof


def update_ancestor_stack(
    nodes: List[Dict[str, Any]],
    seen_keys: set[str],
    ancestor_stack: List[Tuple[int, str]],
) -> List[Dict[str, Any]]:
    new_nodes: List[Dict[str, Any]] = []
    for node in nodes:
        node_id = str(node.get("id") or "").strip()
        key = f"id:{node_id}" if node_id else f"pos:{node.get('abs_y', 0)}:{node.get('depth', 0)}:{normalize_vn_text(str(node.get('text') or ''))}"
        if key in seen_keys:
            continue
        seen_keys.add(key)
        depth = int(node.get("depth", 0))
        text = str(node.get("text") or "")
        while ancestor_stack and ancestor_stack[-1][0] >= depth:
            ancestor_stack.pop()
        ancestors = [item[1] for item in ancestor_stack]
        enriched = dict(node)
        enriched["ancestors"] = ancestors
        enriched["parent_text"] = ancestors[-1] if ancestors else ""
        ancestor_stack.append((depth, text))
        new_nodes.append(enriched)
    return new_nodes


class AdminWebDriver:
    """Connects to Chrome Debug (CDP) for Admin tasks: temp password reset, account lookup, org code lookup."""

    def __init__(
        self,
        cdp_url: str = DEFAULT_ADMIN_CDP_URL,
        users_url: str = DEFAULT_ADMIN_USERS_URL,
        org_tree_url: str = DEFAULT_ADMIN_ORG_TREE_URL,
        logger: Optional[logging.Logger] = None,
        masker: Optional[SecretMaskingFilter] = None,
        on_status: Optional[Callable[[str], None]] = None,
        admin_username: str = "",
        admin_password: str = "",
    ):
        self._cdp_url = cdp_url.rstrip("/")
        self._users_url = users_url
        self._org_tree_url = org_tree_url
        self._logger = logger or logging.getLogger("vtvl_auto")
        self._masker = masker or get_secret_masker()
        self._on_status = on_status
        self._admin_username = (admin_username or "").strip()
        self._admin_password = admin_password or ""
        if self._admin_password:
            self._masker.register_secret(self._admin_password)

        self._pw: Any = None
        self._browser: Any = None
        self._context: Any = None
        self._page: Any = None

        self._page_load_ms = 30000
        self._action_ms = 12000
        self._search_settle_ms = 1500
        self._modal_wait_ms = 12000
        self._post_reset_wait_ms = 16000

        self._org_cache: Dict[Tuple[str, str], OrgLookupResult] = {}
        self._pheduyet_cache: Dict[str, Tuple[str, str, str]] = {}
        self._kekhai_cache: Dict[Tuple[str, str], Tuple[str, str, str]] = {}

    def _emit_status(self, msg: str) -> None:
        if self._on_status:
            try:
                self._on_status(msg)
            except Exception:
                pass

    def _cdp_port_from_url(self) -> int:
        try:
            parsed = urlparse(self._cdp_url)
            if parsed.port:
                return int(parsed.port)
        except Exception:
            pass
        return 9222

    def connect(
        self,
        auto_launch: bool = True,
        stop_event: Optional[threading.Event] = None,
    ) -> None:
        from playwright.sync_api import sync_playwright

        ok, _ = check_cdp_status(self._cdp_url, timeout=2.0)
        if not ok:
            if not auto_launch:
                raise AdminWebError(f"Chưa kết nối được Chrome Quản trị tại {self._cdp_url}.")
            port = self._cdp_port_from_url()
            self._logger.info(
                "[Admin Web] Chrome Quản trị (cổng %d) chưa mở -> tự động mở Google Chrome tới %s ...",
                port,
                self._users_url,
            )
            self._emit_status(f"Đang tự động bật Chrome Quản trị (cổng {port})...")
            try:
                launch_chrome_debug(cdp_port=port, target_url=self._users_url)
            except Exception as exc:
                raise AdminWebError(f"Không thể tự động bật Google Chrome Quản trị: {exc}") from exc

            # Wait up to 20s for Chrome CDP endpoint to come online
            deadline = time.monotonic() + 20.0
            while time.monotonic() < deadline:
                if stop_event is not None and stop_event.is_set():
                    raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")
                ok, _ = check_cdp_status(self._cdp_url, timeout=1.2)
                if ok:
                    break
                time.sleep(0.5)
            if not ok:
                raise AdminWebError(
                    f"Đã tự động mở Google Chrome nhưng cổng {self._cdp_url} chưa phản hồi sau 20 giây. "
                    "Hãy kiểm tra xem có cửa sổ Chrome nào đang giữ cổng này không."
                )

        if self._pw is None:
            self._pw = sync_playwright().start()

        self._logger.info("[Admin Web] Đang kết nối Chrome Quản trị tại %s ...", self._cdp_url)
        self._browser = self._pw.chromium.connect_over_cdp(self._cdp_url)
        self._page = self._pick_best_page()
        if self._page is None:
            if self._browser.contexts:
                self._context = self._browser.contexts[0]
                self._page = self._context.new_page()
            else:
                raise AdminWebError("Không tìm thấy cửa sổ trình duyệt trong Chrome Quản trị.")
        else:
            self._context = self._page.context

        # Always force Admin Chrome window to maximized full screen so all columns & buttons are visible
        maximize_playwright_page(self._page, logger=self._logger)

        cur_url = (self._page.url or "").lower()
        if not cur_url or cur_url.startswith("about:") or cur_url.startswith("chrome://"):
            self._page.goto(self._users_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
            self._page.wait_for_timeout(self._search_settle_ms)

    def _get_live_url(self, page: Any) -> str:
        """Read the LIVE browser URL via JS evaluation (pumps Playwright Sync CDP events so URL is never stale!)."""
        if page is None:
            return ""
        try:
            href = page.evaluate("() => window.location.href")
            if isinstance(href, str) and href.strip():
                return href.strip()
        except Exception:
            pass
        try:
            return str(getattr(page, "url", "") or "").strip()
        except Exception:
            return ""

    def _is_page_login(self, page: Any) -> bool:
        if page is None:
            return False
        url = self._get_live_url(page).lower()
        for frag in ("/login", "/dang-nhap", "/auth", "openid-connect/auth", "/realms/", "/login-actions/"):
            if frag in url:
                return True
        try:
            pwd = page.locator('input[type="password"]')
            if pwd.count() > 0 and pwd.first.is_visible():
                return True
        except Exception:
            pass
        return False

    def _find_any_logged_in_page(self) -> Any:
        """Scan all open CDP tabs: if user completed login in any tab on target host, return that tab."""
        if self._browser is None:
            return None
        host = (urlparse(self._users_url).netloc or "").lower()
        try:
            for ctx in self._browser.contexts:
                for page in ctx.pages:
                    try:
                        if page.is_closed():
                            continue
                        live_url = self._get_live_url(page).lower()
                        if host and host in live_url and not self._is_page_login(page):
                            return page
                    except Exception:
                        continue
        except Exception:
            pass
        return None

    def _try_auto_login_admin(self) -> bool:
        """Attempt ONE safe auto-login on Keycloak when admin_username + admin_password are configured.
        Never retries in a loop so a wrong password can never trigger account lockout.
        """
        if not (self._admin_username and self._admin_password) or self._page is None:
            return False
        try:
            u_loc = self._first_visible(
                self._page,
                ["#username", 'input[name="username"]', 'input[placeholder*="tên đăng nhập" i]'],
            )
            p_loc = self._first_visible(
                self._page,
                ["#password", 'input[name="password"]', 'input[type="password"]'],
            )
            s_loc = self._first_visible(
                self._page,
                ["button#kc-login", "input#kc-login", 'button[type="submit"]', 'input[type="submit"]'],
            )
            if u_loc is None or p_loc is None or s_loc is None:
                return False

            self._logger.info(
                "[Admin Web] Đã cấu hình TK Quản trị '%s' -> đang tự động điền đăng nhập Chrome Quản trị...",
                self._admin_username,
            )
            self._emit_status(f"Đang tự động đăng nhập tài khoản quản trị '{self._admin_username}'...")
            verified = False
            for _ in range(3):
                u_loc.fill("", timeout=self._action_ms)
                u_loc.fill(self._admin_username, timeout=self._action_ms)
                p_loc.fill("", timeout=self._action_ms)
                p_loc.fill(self._admin_password, timeout=self._action_ms)
                self._page.wait_for_timeout(200)
                try:
                    if (
                        u_loc.input_value(timeout=3000) == self._admin_username
                        and p_loc.input_value(timeout=3000) == self._admin_password
                    ):
                        verified = True
                        break
                except Exception:
                    pass
                self._page.wait_for_timeout(250)
            if not verified:
                self._logger.warning(
                    "[Admin Web] Không xác minh khớp đủ TK/MK Quản trị trên form Keycloak -> chờ đăng nhập thủ công."
                )
                return False
            s_loc.click(timeout=self._action_ms)
            self._page.wait_for_timeout(1800)
            return True
        except Exception as exc:
            self._logger.warning("[Admin Web] Tự động đăng nhập quản trị chưa thành công (%s) -> chờ đăng nhập thủ công.", exc)
            return False

    def _wait_for_admin_login_if_needed(
        self,
        wait_login_sec: int = 180,
        stop_event: Optional[threading.Event] = None,
    ) -> None:
        """If Chrome Quản trị is on the Keycloak login screen, auto-login (if configured) or wait
        patiently for user to sign in and resume AUTOMATICALLY the moment login completes.
        CRITICAL: Always pump Playwright Sync's event loop via wait_for_timeout() + live URL check
        (never pure time.sleep() + cached page.url, which freezes URL updates for the full 180s!).
        """
        if not self._is_login_page():
            return

        # Attempt 1 automatic Keycloak login if user configured admin_username + admin_password
        if self._admin_username and self._admin_password:
            if self._try_auto_login_admin():
                # Give Keycloak -> SPA redirect up to 10s to finish settling
                for _ in range(10):
                    if stop_event is not None and stop_event.is_set():
                        raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")
                    if self._page is not None and not self._page.is_closed() and not self._is_login_page():
                        self._page.wait_for_timeout(1000)
                        if not self._page.is_closed() and not self._is_login_page():
                            self._logger.info("[Admin Web] Đã tự động đăng nhập quản trị thành công -> chạy tiếp!")
                            return
                    try:
                        self._page.wait_for_timeout(1000)
                    except Exception:
                        time.sleep(0.5)
                self._logger.warning(
                    "[Admin Web] Tự đăng nhập quản trị chưa chuyển qua màn hình đăng nhập (kiểm tra lại TK/MK hoặc OTP) -> "
                    "vui lòng hoàn tất đăng nhập trên Chrome..."
                )

        if wait_login_sec <= 0:
            raise NotLoggedInError(
                f"Chrome Quản trị đang ở màn hình đăng nhập ({self._get_live_url(self._page)}). "
                "Vui lòng đăng nhập tài khoản quản trị thành phố rồi chạy lại."
            )
        self._logger.info(
            "[Admin Web] Cửa sổ Chrome Quản trị đang ở màn hình đăng nhập -> "
            "hãy đăng nhập tài khoản quản trị thành phố (tool tự chờ tối đa %ds và TỰ ĐỘNG chạy tiếp ngay khi đăng nhập xong)...",
            wait_login_sec,
        )
        self._emit_status("Đang chờ đăng nhập tài khoản quản trị trên cửa sổ Chrome vừa bật (xong sẽ tự chạy tiếp)...")
        deadline = time.monotonic() + wait_login_sec
        while time.monotonic() < deadline:
            if stop_event is not None and stop_event.is_set():
                raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")
            try:
                if self._page is None or self._page.is_closed():
                    recovered = self._find_any_logged_in_page() or self._pick_best_page()
                    if recovered is not None and not recovered.is_closed():
                        self._page = recovered
                        self._context = recovered.context
                    else:
                        raise NotLoggedInError("Cửa sổ Chrome Quản trị đã bị đóng trước khi hoàn tất đăng nhập.")

                if not self._is_login_page():
                    self._page.wait_for_timeout(1200)
                    if not self._page.is_closed() and not self._is_login_page():
                        self._logger.info("[Admin Web] Đã xác nhận đăng nhập quản trị thành công -> tự động chạy tiếp!")
                        return

                other_logged = self._find_any_logged_in_page()
                if other_logged is not None and other_logged is not self._page:
                    self._page = other_logged
                    self._context = other_logged.context
                    self._page.wait_for_timeout(800)
                    self._logger.info("[Admin Web] Đã phát hiện tab Chrome Quản trị đăng nhập thành công -> tự động chạy tiếp!")
                    return
            except NotLoggedInError:
                raise
            except EmergencyStopError:
                raise
            except Exception as exc:
                # Ignore transient execution-context-destroyed errors mid-redirect; only fail if page vanished
                if self._page is None or self._page.is_closed():
                    raise NotLoggedInError(f"Mất kết nối tới cửa sổ Chrome Quản trị khi chờ đăng nhập: {exc}") from exc

            # CRITICAL: Pump Playwright Sync event loop so CDP navigation events update page.url immediately!
            try:
                self._page.wait_for_timeout(1000)
            except Exception:
                time.sleep(0.5)
        raise NotLoggedInError(
            f"Quá thời gian chờ ({wait_login_sec}s) đăng nhập tài khoản quản trị trên Chrome Quản trị."
        )

    def close(self) -> None:
        """Detach cleanly WITHOUT closing the user's Admin Chrome Debug window."""
        try:
            if self._pw is not None:
                self._pw.stop()
        except Exception:
            pass
        self._pw = None
        self._browser = None
        self._context = None
        self._page = None

    def _pick_best_page(self) -> Any:
        parsed = urlparse(self._users_url)
        host = (parsed.netloc or "").lower()
        path = (parsed.path or "").lower()
        best_page = None
        best_score = -1
        for ctx in self._browser.contexts:
            for page in ctx.pages:
                try:
                    if page.is_closed() is True:
                        continue
                except Exception:
                    pass
                url = (self._get_live_url(page) or "").lower()
                score = 0
                if host and host in url:
                    score += 10
                if path and path in url:
                    score += 5
                if score == 0 and any(tok in url for tok in ("dcs.vn", "openid-connect/auth", "/realms/", "/auth/", "/login")):
                    score = 6
                elif score == 0 and url and not url.startswith(("chrome://", "about:", "devtools://")):
                    score = 1
                if score > best_score and score > 0:
                    best_score = score
                    best_page = page
        return best_page

    def _first_visible(self, root: Any, candidates: List[str]) -> Any:
        for sel in candidates:
            try:
                loc = root.locator(sel)
                for i in range(loc.count()):
                    item = loc.nth(i)
                    if item.is_visible():
                        return item
            except Exception:
                continue
        return None

    def _wait_for_visible(self, root: Any, candidates: List[str], timeout_ms: int, label: str) -> Any:
        elapsed = 0
        step = 200
        while elapsed <= max(timeout_ms, 500):
            found = self._first_visible(root, candidates)
            if found is not None:
                return found
            self._page.wait_for_timeout(step)
            elapsed += step
        raise AdminWebError(f"Không tìm thấy phần tử '{label}' sau {timeout_ms}ms.")

    def _is_login_page(self) -> bool:
        assert self._page is not None
        return self._is_page_login(self._page)

    def _wait_loading_gone(self) -> None:
        assert self._page is not None
        for sel in (".ant-spin-spinning", '[aria-busy="true"]'):
            try:
                loc = self._page.locator(sel)
                if loc.count() > 0 and loc.first.is_visible():
                    loc.first.wait_for(state="hidden", timeout=self._page_load_ms)
            except Exception:
                continue

    # ------------------------------------------------------------------
    # /nguoi-dung: Search, filter, reset & read temp password
    # ------------------------------------------------------------------
    _USERS_SEARCH_SELECTORS: List[str] = [
        'input[placeholder="Tìm họ tên, tên đăng nhập, cơ quan"]',
        'input[placeholder*="tên đăng nhập" i]',
        'input[placeholder*="họ tên" i]',
        'input[placeholder="Tìm tên, username..."]',
        'input[placeholder*="username" i]',
        'input[placeholder*="Tìm tên" i]',
        'input[placeholder*="Tìm" i]',
        "input.ant-input",
        ".ant-input-affix-wrapper input",
    ]

    _ORG_SEARCH_SELECTORS: List[str] = [
        'input[placeholder="Tìm tên hoặc mã cơ quan"]',
        'input[placeholder*="mã cơ quan" i]',
        'input[placeholder*="cơ quan" i]',
        'input[placeholder*="Tìm" i]',
        "input.ant-input",
        ".ant-input-affix-wrapper input",
    ]

    def _wait_for_visible_or_login(
        self,
        candidates: List[str],
        timeout_ms: int,
        label: str,
        wait_login_sec: int = 180,
        stop_event: Optional[threading.Event] = None,
    ) -> Any:
        """Wait for an Admin page control; if SPA redirects late to Keycloak login mid-wait, wait for login & resume!"""
        elapsed = 0
        step = 250
        while elapsed <= max(timeout_ms, 500):
            if stop_event is not None and stop_event.is_set():
                raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")
            if self._is_login_page():
                self._wait_for_admin_login_if_needed(wait_login_sec=wait_login_sec, stop_event=stop_event)
                elapsed = 0
                continue
            found = self._first_visible(self._page, candidates)
            if found is not None:
                return found
            self._page.wait_for_timeout(step)
            elapsed += step
        raise AdminWebError(f"Không tìm thấy phần tử '{label}' sau {timeout_ms}ms.")

    def ensure_users_page_ready(
        self,
        wait_login_sec: int = 180,
        stop_event: Optional[threading.Event] = None,
    ) -> None:
        if self._page is None:
            raise AdminWebError("AdminWebDriver chưa kết nối (chưa gọi connect()).")
        self._wait_for_admin_login_if_needed(wait_login_sec=wait_login_sec, stop_event=stop_event)

        if "/nguoi-dung" not in (self._page.url or "").lower():
            nav = self._first_visible(
                self._page,
                ['a[href*="/nguoi-dung"]', 'li:has-text("Người dùng")', 'span:has-text("Người dùng")'],
            )
            if nav is not None:
                nav.click(timeout=self._action_ms)
                self._page.wait_for_timeout(self._search_settle_ms)
            else:
                self._page.goto(self._users_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
                self._page.wait_for_timeout(self._search_settle_ms)

        self._wait_for_admin_login_if_needed(wait_login_sec=wait_login_sec, stop_event=stop_event)
        if "/nguoi-dung" not in (self._page.url or "").lower():
            self._page.goto(self._users_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
            self._page.wait_for_timeout(self._search_settle_ms)

        self._wait_for_visible_or_login(
            self._USERS_SEARCH_SELECTORS,
            self._page_load_ms,
            "ô tìm kiếm /nguoi-dung",
            wait_login_sec=wait_login_sec,
            stop_event=stop_event,
        )

    def _resolve_user_table_headers(self, table_loc: Any) -> Dict[str, int]:
        expected = {
            "full_name": ("họ tên", "họ và tên", "ho ten", "ho va ten", "tên đơn vị"),
            "username": ("tên đăng nhập", "ten dang nhap", "username"),
            "organization": ("cơ quan chủ quản", "co quan chu quan", "đơn vị", "don vi", "cơ quan", "co quan"),
            "status": ("trạng thái", "trang thai"),
        }
        ths = table_loc.locator("thead th")
        headers = [_clean_text(ths.nth(i).inner_text()).casefold() for i in range(ths.count())]
        resolved: Dict[str, int] = {}
        for k, cands in expected.items():
            for c in cands:
                if c in headers:
                    resolved[k] = headers.index(c)
                    break
        missing = [k for k in expected if k not in resolved]
        if missing:
            raise AdminWebError(f"Không tìm thấy cột bắt buộc trên bảng /nguoi-dung: {missing} (headers={headers})")
        return resolved

    def _parse_user_table(self) -> List[WebUserRow]:
        assert self._page is not None
        tbl = self._wait_for_visible(self._page, [".ant-table table", "table"], self._action_ms, "bảng người dùng")
        col_idx = self._resolve_user_table_headers(tbl)
        rows = tbl.locator("tbody tr")
        max_req = max(col_idx.values())
        out: List[WebUserRow] = []
        for i in range(rows.count()):
            cells = rows.nth(i).locator("td")
            if cells.count() <= max_req:
                continue
            username = _clean_text(cells.nth(col_idx["username"]).inner_text())
            if not username:
                continue
            status_raw = _clean_text(cells.nth(col_idx["status"]).inner_text())
            out.append(
                WebUserRow(
                    full_name=_clean_text(cells.nth(col_idx["full_name"]).inner_text()),
                    username=username,
                    organization=_clean_text(cells.nth(col_idx["organization"]).inner_text()),
                    status_raw=status_raw,
                    status=parse_web_status(status_raw),
                    row_index_in_table=i,
                )
            )
        return out

    def select_role_filter(self, role_key: str) -> bool:
        if self._page is None:
            return False
        labels = {"all": "Mọi vai trò", "kekhai": "Cán bộ kê khai", "pheduyet": "Người phê duyệt"}
        target = labels.get(role_key, role_key)
        dropdown = self._first_visible(
            self._page,
            ['.ant-select:has([aria-label="Lọc vai trò"])', ".ant-select"],
        )
        if dropdown is None:
            return False
        if _clean_text(dropdown.inner_text()).casefold() == target.casefold():
            return True

        for attempt in range(2):
            try:
                if "ant-select-open" not in (dropdown.get_attribute("class") or ""):
                    dropdown.click(timeout=self._action_ms)
                # Wait up to 2s for Ant Design 5 ant-slide-up-enter animation to finish (can throttle when unfocused!)
                open_dd = None
                dd_loc = self._page.locator(".ant-select-dropdown:not(.ant-select-dropdown-hidden)")
                for _ in range(14):
                    self._page.wait_for_timeout(150)
                    if dd_loc.count() > 0:
                        cand = dd_loc.last
                        if cand.is_visible() and "ant-slide-up-enter-start" not in (cand.get_attribute("class") or ""):
                            open_dd = cand
                            break
                if open_dd is None and dd_loc.count() > 0:
                    open_dd = dd_loc.last

                root = open_dd if open_dd is not None else self._page
                opt_sels = [
                    f'.ant-select-item-option[title="{target}"]',
                    f'.ant-select-item-option:has-text("{target}")',
                ]

                def _find_opt(scope: Any) -> Any:
                    for sel in opt_sels:
                        try:
                            loc = scope.locator(sel)
                            if loc.count() > 0:
                                return loc.first
                        except Exception:
                            continue
                    return None

                opt = _find_opt(root)
                # Scroll Ant Design virtual list if the target role option is below the fold (13+ items!)
                if opt is None and open_dd is not None:
                    holder = open_dd.locator(".rc-virtual-list-holder").first
                    if holder.count() > 0:
                        for scroll_y in (0, 140, 280, 420, 600):
                            try:
                                holder.evaluate("(el, y) => { el.scrollTop = y; }", scroll_y)
                                self._page.wait_for_timeout(150)
                            except Exception:
                                break
                            opt = _find_opt(open_dd)
                            if opt is not None:
                                break

                if opt is None:
                    self._page.keyboard.press("Escape")
                    continue

                try:
                    opt.scroll_into_view_if_needed(timeout=2000)
                except Exception:
                    pass
                try:
                    opt.click(force=True, timeout=self._action_ms)
                except Exception:
                    opt.evaluate("(el) => el.click()")

                self._page.wait_for_timeout(self._search_settle_ms)
                self._wait_loading_gone()
                if _clean_text(dropdown.inner_text()).casefold() == target.casefold():
                    return True
            except Exception as exc:
                self._logger.debug("select_role_filter('%s') attempt %d error: %s", role_key, attempt + 1, exc)
                try:
                    self._page.keyboard.press("Escape")
                    self._page.wait_for_timeout(200)
                except Exception:
                    pass
        return _clean_text(dropdown.inner_text()).casefold() == target.casefold()

    def search_users(
        self,
        query: str,
        expected_prefix: Optional[AccountPrefix] = None,
    ) -> List[WebUserRow]:
        assert self._page is not None
        search_input = self._wait_for_visible(
            self._page,
            self._USERS_SEARCH_SELECTORS,
            self._action_ms,
            "ô tìm kiếm /nguoi-dung",
        )
        search_input.click(timeout=self._action_ms)
        search_input.fill("", timeout=self._action_ms)
        search_input.fill(query, timeout=self._action_ms)
        search_input.press("Enter")
        self._page.wait_for_timeout(self._search_settle_ms)
        self._wait_loading_gone()
        rows = self._parse_user_table()
        # Guard against Ant Design search debounce / delayed table refresh returning stale rows from previous role!
        if expected_prefix is not None and rows and not any(detect_prefix(r.username) == expected_prefix for r in rows):
            for _ in range(6):
                self._page.wait_for_timeout(500)
                self._wait_loading_gone()
                rows = self._parse_user_table()
                if not rows or any(detect_prefix(r.username) == expected_prefix for r in rows):
                    break
        return rows

    def find_exact_user(self, username: str) -> Tuple[Optional[WebUserRow], List[WebUserRow]]:
        rows = self.search_users(username)
        target = username.strip().casefold()
        exact = [r for r in rows if r.username.strip().casefold() == target]
        return (exact[0], exact) if len(exact) == 1 else (None, exact)

    def _find_exact_row_locator(self, username: str) -> Any:
        assert self._page is not None
        tbl = self._wait_for_visible(self._page, [".ant-table table", "table"], self._action_ms, "bảng người dùng")
        col_idx = self._resolve_user_table_headers(tbl)
        rows = tbl.locator("tbody tr")
        target = username.strip().casefold()
        for i in range(rows.count()):
            row = rows.nth(i)
            cells = row.locator("td")
            if cells.count() <= col_idx["username"]:
                continue
            if _clean_text(cells.nth(col_idx["username"]).inner_text()).casefold() == target:
                return row
        raise AdminWebError(f"Không thấy dòng tài khoản '{username}' trên bảng hiện tại.")

    def _read_temp_password_from_modal(self, modal_loc: Any) -> str:
        # Tier 1: Direct known CSS selectors (.temp-pass, readonly input)
        for sel in (".temp-pass", "code.temp-pass", "input[readonly]", "code", ".ant-typography-copy"):
            try:
                loc = modal_loc.locator(sel)
                for i in range(loc.count()):
                    el = loc.nth(i)
                    if not el.is_visible():
                        continue
                    tag = (el.evaluate("(n) => (n.tagName || '').toLowerCase()") or "").lower()
                    raw = el.input_value() if tag in ("input", "textarea") else el.inner_text()
                    cand = _extract_password_candidate(raw)
                    if cand:
                        return cand
            except Exception:
                continue

        # Tier 2: Computed-style dashed border probe
        try:
            probe = modal_loc.evaluate(
                """(root) => {
                    for (const el of root.querySelectorAll('*')) {
                        const cs = window.getComputedStyle(el);
                        const bs = [cs.borderTopStyle, cs.borderRightStyle, cs.borderBottomStyle, cs.borderLeftStyle];
                        if (!bs.some((s) => s === 'dashed')) continue;
                        const rect = el.getBoundingClientRect();
                        if (rect.width === 0 || rect.height === 0) continue;
                        const txt = (el.innerText || el.textContent || '').trim();
                        if (txt) return txt;
                    }
                    return '';
                }"""
            )
            cand = _extract_password_candidate(str(probe or ""))
            if cand:
                return cand
        except Exception:
            pass

        # Tier 3: Fallback click 'Chép' -> read Win32 clipboard -> wipe immediately in finally
        copy_btn = self._first_visible(modal_loc, ['button:has-text("Chép")', 'button:has-text("Sao chép")'])
        if copy_btn is None:
            raise AdminWebError("Không đọc được MK tạm trong modal và không thấy nút 'Chép'.")
        _win32_clipboard_clear()
        copy_btn.click(timeout=self._action_ms)
        assert self._page is not None
        self._page.wait_for_timeout(350)
        copied = _win32_clipboard_read_and_clear().strip()
        if not copied:
            raise AdminWebError("Đã bấm 'Chép' nhưng clipboard trống.")
        return copied

    def reset_password_and_read_temp(
        self,
        user: WebUserRow,
        on_temp_password_ready: Callable[[str], None],
    ) -> str:
        """Reset password for `user`, extract temp password, invoke `on_temp_password_ready` BEFORE closing modal!"""
        assert self._page is not None
        row_loc = self._find_exact_row_locator(user.username)
        edit_btn = self._first_visible(row_loc, ['button:has-text("Sửa")', 'a:has-text("Sửa")'])
        if edit_btn is None:
            raise AdminWebError(f"Không tìm thấy nút 'Sửa' trên dòng '{user.username}'.")
        edit_btn.click(timeout=self._action_ms)

        edit_modal = self._wait_for_visible(
            self._page,
            ['.ant-modal[role="dialog"]:has-text("Lưu thông tin")', '[role="dialog"]:has-text("Đặt lại mật khẩu")'],
            self._modal_wait_ms,
            "modal Sửa tài khoản",
        )
        reset_btn = self._wait_for_visible(
            edit_modal,
            ['button:has-text("Đặt lại mật khẩu")'],
            self._modal_wait_ms,
            "nút Đặt lại mật khẩu",
        )
        reset_btn.click(timeout=self._action_ms)

        confirm_modal = self._wait_for_visible(
            self._page,
            ['[role="dialog"]:has-text("Đặt lại mật khẩu?")', '.ant-modal-confirm:has-text("Đặt lại mật khẩu")'],
            self._modal_wait_ms,
            "hộp xác nhận Đặt lại mật khẩu?",
        )
        confirm_btn = self._wait_for_visible(
            confirm_modal,
            ['button.ant-btn-primary:has-text("Đặt lại mật khẩu")', 'button:has-text("Đặt lại mật khẩu")'],
            self._modal_wait_ms,
            "nút xác nhận Đặt lại mật khẩu",
        )
        confirm_btn.click(timeout=self._action_ms)

        tp_modal = self._wait_for_visible(
            self._page,
            ['[role="dialog"]:has-text("Mật khẩu tạm thời")', '.ant-modal:has-text("Mật khẩu tạm thời")'],
            self._post_reset_wait_ms,
            "hộp Mật khẩu tạm thời",
        )

        temp_pwd = self._read_temp_password_from_modal(tp_modal)
        self._masker.register_secret(temp_pwd)
        self._logger.info("[Admin Web] Đã đọc MK tạm cho '%s': %s", user.username, mask_password_summary(temp_pwd))

        # CRITICAL: Persist to Excel BEFORE clicking 'Đã bàn giao, đóng'!
        # If Excel save fails (e.g. file open in MS Excel), exception propagates and modal stays OPEN!
        on_temp_password_ready(temp_pwd)

        handover_btn = self._wait_for_visible(
            tp_modal,
            ['button:has-text("Đã bàn giao, đóng")', 'button.ant-btn-primary:has-text("đóng")'],
            self._modal_wait_ms,
            "nút Đã bàn giao, đóng",
        )
        handover_btn.click(timeout=self._action_ms)
        try:
            tp_modal.wait_for(state="hidden", timeout=self._modal_wait_ms)
        except Exception:
            self._page.wait_for_timeout(400)

        still_edit = self._first_visible(
            self._page, ['.ant-modal[role="dialog"]:has-text("Lưu thông tin")']
        )
        if still_edit is not None:
            cancel_btn = self._first_visible(still_edit, ['button:has-text("Hủy")', 'button[aria-label="Close"]'])
            if cancel_btn is not None:
                try:
                    cancel_btn.click(timeout=self._action_ms)
                    self._page.wait_for_timeout(300)
                except Exception:
                    pass
        return temp_pwd

    # ------------------------------------------------------------------
    # /to-chuc: Virtual-scroll Organization Tree lookup (Mã cơ quan -> col D)
    # ------------------------------------------------------------------
    def ensure_org_tree_page_ready(
        self,
        wait_login_sec: int = 180,
        stop_event: Optional[threading.Event] = None,
    ) -> None:
        if self._page is None:
            raise AdminWebError("AdminWebDriver chưa kết nối.")
        self._wait_for_admin_login_if_needed(wait_login_sec=wait_login_sec, stop_event=stop_event)
        if "/to-chuc" not in (self._page.url or "").lower():
            nav = self._first_visible(self._page, ['a[href*="/to-chuc"]', 'span:has-text("Tổ chức")'])
            if nav is not None:
                nav.click(timeout=self._action_ms)
                self._page.wait_for_timeout(self._search_settle_ms)
            else:
                self._page.goto(self._org_tree_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
                self._page.wait_for_timeout(self._search_settle_ms)
        self._wait_for_admin_login_if_needed(wait_login_sec=wait_login_sec, stop_event=stop_event)
        if "/to-chuc" not in (self._page.url or "").lower():
            self._page.goto(self._org_tree_url, wait_until="domcontentloaded", timeout=self._page_load_ms)
            self._page.wait_for_timeout(self._search_settle_ms)
        self._wait_for_visible_or_login(
            self._ORG_SEARCH_SELECTORS,
            self._page_load_ms,
            "ô tìm kiếm Cây tổ chức",
            wait_login_sec=wait_login_sec,
            stop_event=stop_event,
        )

    def _extract_org_detail(self) -> OrgInfo:
        assert self._page is not None
        info_tab = self._first_visible(self._page, ['[role="tab"][id$="-tab-info"]', '[role="tab"]:has-text("Thông tin")'])
        if info_tab is not None:
            try:
                if info_tab.get_attribute("aria-selected") != "true":
                    info_tab.click(timeout=self._action_ms)
                    self._page.wait_for_timeout(300)
            except Exception:
                pass
        panel = self._wait_for_visible(
            self._page,
            ['[role="tabpanel"][id$="-panel-info"] dl.dl', "dl.dl"],
            self._action_ms,
            "panel Thông tin cơ quan",
        )
        pairs: Dict[str, str] = panel.evaluate(
            """(dl) => {
                const norm = (s) => (s || '').replace(/\\s+/g, ' ').trim();
                const out = {};
                for (const dt of dl.querySelectorAll('dt')) {
                    const k = norm(dt.innerText || dt.textContent).toLowerCase();
                    const dd = dt.nextElementSibling;
                    if (dd && dd.matches('dd')) out[k] = norm(dd.innerText || dd.textContent);
                }
                return out;
            }"""
        )

        def _get(labels: Tuple[str, ...]) -> str:
            for lbl in labels:
                k = normalize_vn_text(lbl)
                for pk, pv in pairs.items():
                    if normalize_vn_text(pk) == k:
                        return pv
            return ""

        return OrgInfo(
            org_code=_get(("Mã cơ quan",)),
            org_name=_get(("Tên cơ quan", "Tên đơn vị")),
            parent_org=_get(("Thuộc", "Cơ quan chủ quản")),
            region=_get(("Vùng",)),
        )

    def _read_visible_tree_nodes(self) -> Tuple[str, List[Dict[str, Any]]]:
        assert self._page is not None
        node_sel = ""
        for cand in ('.ant-tree-treenode[role="treeitem"]', ".ant-tree-treenode"):
            if self._first_visible(self._page, [cand]) is not None:
                node_sel = cand
                break
        if not node_sel:
            return "", []
        raw_nodes: List[Dict[str, Any]] = self._page.locator(node_sel).evaluate_all(
            """(els) => {
                const norm = (s) => (s || '').replace(/\\s+/g, ' ').trim();
                const inner = document.querySelector('.ant-tree-list-holder-inner');
                let baseY = 0;
                if (inner && inner.style && inner.style.transform) {
                    const m = inner.style.transform.match(/translateY\\(([-0-9.]+)px\\)/);
                    if (m) baseY = Math.round(parseFloat(m[1]));
                }
                return els.map((el, idx) => {
                    const rect = el.getBoundingClientRect();
                    const titleEl = el.querySelector('.ant-tree-title');
                    const depth = el.querySelectorAll('.ant-tree-indent-unit').length;
                    return {
                        index: idx,
                        id: el.getAttribute('id') || '',
                        abs_y: baseY + (el.offsetTop || 0),
                        visible: rect.width > 0 && rect.height > 0,
                        depth,
                        text: norm(titleEl ? (titleEl.innerText || titleEl.textContent) : (el.innerText || el.textContent)),
                    };
                }).filter((n) => n.visible && n.text);
            }"""
        )
        return node_sel, raw_nodes

    def _click_tree_node_and_read(self, node_sel: str, node: Dict[str, Any], expected_unit: str) -> OrgInfo:
        assert self._page is not None
        node_id = str(node.get("id") or "").strip()
        node_loc = None
        if node_id:
            esc = node_id.replace('"', '\\"')
            by_id = self._page.locator(f'[id="{esc}"]')
            if by_id.count() > 0:
                node_loc = by_id.first
        if node_loc is None:
            node_loc = self._page.locator(node_sel).nth(int(node["index"]))
        click_loc = node_loc.locator(".ant-tree-node-content-wrapper").first
        if click_loc.count() > 0 and click_loc.is_visible():
            click_loc.click(timeout=self._action_ms)
        else:
            node_loc.click(timeout=self._action_ms)
        self._page.wait_for_timeout(450)
        self._wait_loading_gone()
        info = self._extract_org_detail()
        for _ in range(3):
            if not expected_unit or unit_name_match_score(expected_unit, info.org_name, str(node.get("text", ""))) > 0:
                break
            self._page.wait_for_timeout(200)
            self._wait_loading_gone()
            info = self._extract_org_detail()
        return info

    def lookup_org_by_code(self, org_code: str) -> Optional[OrgInfo]:
        code_clean = (org_code or "").strip()
        if not code_clean:
            return None
        assert self._page is not None
        search_input = self._wait_for_visible(
            self._page,
            self._ORG_SEARCH_SELECTORS,
            self._action_ms,
            "ô tìm kiếm Cây tổ chức",
        )
        search_input.click(timeout=self._action_ms)
        search_input.fill("", timeout=self._action_ms)
        search_input.fill(code_clean, timeout=self._action_ms)
        try:
            search_input.press("Enter")
        except Exception:
            pass
        self._page.wait_for_timeout(self._search_settle_ms)
        self._wait_loading_gone()
        node_sel, vis_nodes = self._read_visible_tree_nodes()
        if not node_sel:
            return None
        for node in vis_nodes[:8]:
            try:
                info = self._click_tree_node_and_read(node_sel, node, "")
                if normalize_vn_text(info.org_code) == normalize_vn_text(code_clean):
                    return info
            except Exception:
                continue
        return None

    def lookup_org_code(self, unit_name: str, ward: str = "") -> OrgLookupResult:
        cache_key = (normalize_vn_text(ward), normalize_vn_text(unit_name))
        if cache_key in self._org_cache:
            return self._org_cache[cache_key]

        assert self._page is not None
        search_input = self._wait_for_visible(
            self._page,
            self._ORG_SEARCH_SELECTORS,
            self._action_ms,
            "ô tìm kiếm Cây tổ chức",
        )
        search_input.click(timeout=self._action_ms)
        search_input.fill("", timeout=self._action_ms)
        search_input.fill(unit_name.strip(), timeout=self._action_ms)
        try:
            search_input.press("Enter")
        except Exception:
            pass
        self._page.wait_for_timeout(self._search_settle_ms)
        self._wait_loading_gone()

        holder_loc = self._page.locator(".ant-tree-list-holder")
        holder = holder_loc.first if (holder_loc.count() > 0 and holder_loc.first.is_visible()) else None
        seen_keys: set[str] = set()
        ancestor_stack: List[Tuple[int, str]] = []
        candidates: List[OrgInfo] = []
        parents: List[str] = []
        deferred: List[Tuple[int, int, Dict[str, Any]]] = []
        total_seen = 0
        node_sel = ""

        def _scroll_metrics(pos: Optional[int] = None) -> Tuple[int, int]:
            assert holder is not None
            if pos is not None:
                m = holder.evaluate("(el, y) => { el.scrollTop = y; return {sh: el.scrollHeight||0, ch: el.clientHeight||0}; }", pos)
            else:
                m = holder.evaluate("(el) => ({sh: el.scrollHeight||0, ch: el.clientHeight||0})")
            return int(m.get("sh", 0)), int(m.get("ch", 0))

        if holder is not None:
            sh, ch = _scroll_metrics(0)
            self._page.wait_for_timeout(150)
            step = max(120, int(ch * 0.65)) if ch > 0 else 250
            pos = 0
            for _ in range(80):
                sh, ch = _scroll_metrics(pos)
                self._page.wait_for_timeout(120)
                cur_sel, vis_nodes = self._read_visible_tree_nodes()
                if cur_sel:
                    node_sel = cur_sel
                new_nodes = update_ancestor_stack(vis_nodes, seen_keys, ancestor_stack)
                total_seen += len(new_nodes)
                for node in new_nodes:
                    score = unit_name_match_score(unit_name, "", str(node["text"]))
                    if score <= 0:
                        continue
                    ancestors = list(node.get("ancestors", []))
                    ward_hit = bool(ward) and any(ward_matches(ward, tree_parent_text=a) for a in ancestors)
                    if ward_hit and len(candidates) < 10:
                        try:
                            info = self._click_tree_node_and_read(node_sel, node, unit_name)
                            candidates.append(info)
                            parents.append(str(node.get("parent_text", "")))
                        except Exception:
                            pass
                        _scroll_metrics(pos)
                        self._page.wait_for_timeout(100)
                    else:
                        deferred.append((score, pos, node))
                if ch <= 0 or pos + ch >= sh:
                    break
                pos += step
        else:
            node_sel, vis_nodes = self._read_visible_tree_nodes()
            new_nodes = update_ancestor_stack(vis_nodes, seen_keys, ancestor_stack)
            total_seen = len(new_nodes)
            for node in new_nodes:
                score = unit_name_match_score(unit_name, "", str(node["text"]))
                if score <= 0:
                    continue
                deferred.append((score, 0, node))

        if not candidates and deferred and node_sel:
            deferred.sort(key=lambda x: x[0], reverse=True)
            for _, saved_pos, node in deferred[:10]:
                try:
                    if holder is not None:
                        _scroll_metrics(saved_pos)
                        self._page.wait_for_timeout(150)
                    info = self._click_tree_node_and_read(node_sel, node, unit_name)
                    candidates.append(info)
                    parents.append(str(node.get("parent_text", "")))
                except Exception:
                    pass

        if not candidates:
            res = OrgLookupResult(
                status=OrgLookupStatus.NOT_FOUND,
                note=f"ORG_CODE_NOT_FOUND: Không thấy cơ quan khớp '{unit_name}' trên /to-chuc",
                candidates_count=total_seen,
            )
        else:
            res = select_best_org_match(unit_name, ward, candidates, tree_parents=parents)

        if res.status != OrgLookupStatus.ERROR:
            self._org_cache[cache_key] = res
        return res

    # ------------------------------------------------------------------
    # Account Resolver: auto-discover missing kekhai & pheduyet usernames
    # ------------------------------------------------------------------
    def prefetch_pheduyet_for_wards(
        self,
        wards: List[str],
        stop_event: Optional[threading.Event] = None,
    ) -> None:
        """Batch pre-fetch all unique secretary (pheduyet) accounts with ONE single dropdown switch."""
        unique_wards: List[Tuple[str, str]] = []
        seen_cores: set[str] = set()
        for w in wards:
            w_clean = (w or "").strip()
            if not w_clean:
                continue
            wc = extract_ward_core(w_clean) or normalize_vn_text(w_clean)
            if wc and wc not in seen_cores and wc not in self._pheduyet_cache:
                seen_cores.add(wc)
                unique_wards.append((wc, w_clean))
        if not unique_wards:
            return

        self._logger.info(
            "[Tự dò TK] Dò nhanh TK Bí thư (pheduyet) cho %d xã/phường (1 lần lọc vai trò)...",
            len(unique_wards),
        )
        self.select_role_filter("pheduyet")
        for idx, (wc, w_clean) in enumerate(unique_wards, start=1):
            if stop_event is not None and stop_event.is_set():
                raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")
            self._emit_status(f"Đang dò TK Bí thư ({idx}/{len(unique_wards)}): {w_clean}...")
            found_rows: List[WebUserRow] = []
            sel_res: Tuple[str, str, str] = ("NOT_FOUND", "", f"Không thấy TK pheduyet cho '{w_clean}'")
            for q in _alt_tone_variants(wc):
                found_rows = self.search_users(q, expected_prefix=AccountPrefix.PHEDUYET)
                if found_rows:
                    sel_res = select_pheduyet_account(w_clean, found_rows)
                    if sel_res[0] == "FOUND":
                        break
            if not found_rows:
                sel_res = select_pheduyet_account(w_clean, found_rows)
            self._pheduyet_cache[wc] = sel_res

    def resolve_accounts_for_row(
        self,
        row: AccountRow,
        use_secretary: bool = True,
        overwrite: bool = False,
        dry_run: bool = False,
        timestamp: str = "",
        reset_role_filter: bool = True,
    ) -> AccountResolveResult:
        ward = row.ward.strip()
        unit_name = row.unit_name.strip()
        doc_code = row.doc_code.strip()

        need_f = overwrite or not row.kekhai_username.strip()
        need_k = use_secretary and (overwrite or not row.pheduyet_username.strip())
        if not need_f and not need_k:
            return AccountResolveResult(
                row_index=row.row_index,
                sheet_name=row.sheet_name,
                ward=ward,
                unit_name=unit_name,
                doc_code=doc_code,
                status=AccountProcessStatus.ACCOUNT_SKIPPED_EXISTING,
                note="Đã có sẵn tên TK.",
                timestamp=timestamp,
            )

        notes: List[str] = []
        if (not ward or not unit_name) and doc_code:
            try:
                self.ensure_org_tree_page_ready()
                org = self.lookup_org_by_code(doc_code)
                if org is not None:
                    if not unit_name and org.org_name:
                        unit_name = org.org_name.strip()
                        notes.append(f"Đơn vị<-{unit_name}")
                    if not ward and org.parent_org:
                        ward = org.parent_org.strip()
                        notes.append(f"Xã/phường<-{ward}")
                self.ensure_users_page_ready()
            except Exception as exc:
                self._logger.warning("Không tra được /to-chuc theo mã %r: %s", doc_code, exc)

        resolved_f, resolved_k = "", ""
        had_ambig, had_nf = False, False
        try:
            if need_f:
                if not unit_name:
                    had_nf = True
                    notes.append("Thiếu tên đơn vị để dò TK nhập liệu")
                else:
                    ck = (extract_ward_core(ward) or normalize_vn_text(ward), normalize_vn_text(unit_name))
                    if ck not in self._kekhai_cache:
                        self.select_role_filter("kekhai")
                        found_rows: List[WebUserRow] = []
                        sel_res: Tuple[str, str, str] = ("NOT_FOUND", "", "")
                        # Try unit_name variants first; if portal abbreviates (e.g. 'MTTQ' vs 'Mặt trận Tổ quốc'),
                        # fall back to searching by ward core (still filtered to role='Cán bộ kê khai')!
                        queries = list(_alt_tone_variants(unit_name))
                        wc_fb = extract_ward_core(ward)
                        if wc_fb:
                            for q_w in _alt_tone_variants(wc_fb):
                                if q_w not in queries:
                                    queries.append(q_w)
                        for q in queries:
                            found_rows = self.search_users(q, expected_prefix=AccountPrefix.KEKHAI)
                            if not found_rows:
                                continue
                            sel_res = select_kekhai_account(unit_name, ward, found_rows)
                            if sel_res[0] == "FOUND":
                                break
                        if not found_rows:
                            sel_res = select_kekhai_account(unit_name, ward, found_rows)
                        self._kekhai_cache[ck] = sel_res
                    st_f, u_f, note_f = self._kekhai_cache[ck]
                    if st_f == "FOUND":
                        resolved_f = u_f
                        notes.append(note_f)
                    elif st_f == "AMBIGUOUS":
                        had_ambig = True
                        notes.append(note_f)
                    else:
                        had_nf = True
                        notes.append(note_f)

            if need_k:
                if not ward:
                    had_nf = True
                    notes.append("Thiếu xã/phường để dò TK bí thư")
                else:
                    wc = extract_ward_core(ward) or normalize_vn_text(ward)
                    if wc not in self._pheduyet_cache:
                        self.select_role_filter("pheduyet")
                        found_rows = []
                        sel_res_k: Tuple[str, str, str] = ("NOT_FOUND", "", f"Không thấy TK pheduyet cho '{ward}'")
                        for q in _alt_tone_variants(wc):
                            found_rows = self.search_users(q, expected_prefix=AccountPrefix.PHEDUYET)
                            if found_rows:
                                sel_res_k = select_pheduyet_account(ward, found_rows)
                                if sel_res_k[0] == "FOUND":
                                    break
                        if not found_rows:
                            sel_res_k = select_pheduyet_account(ward, found_rows)
                        self._pheduyet_cache[wc] = sel_res_k
                    st_k, u_k, note_k = self._pheduyet_cache[wc]
                    if st_k == "FOUND":
                        resolved_k = u_k
                        notes.append(note_k)
                    elif st_k == "AMBIGUOUS":
                        had_ambig = True
                        notes.append(note_k)
                    else:
                        had_nf = True
                        notes.append(note_k)
        finally:
            if reset_role_filter:
                try:
                    self.select_role_filter("all")
                except Exception:
                    pass

        if dry_run:
            status = AccountProcessStatus.DRY_RUN
        elif had_ambig and not resolved_f and not resolved_k:
            status = AccountProcessStatus.ACCOUNT_AMBIGUOUS
        elif had_nf and not resolved_f and not resolved_k:
            status = AccountProcessStatus.ACCOUNT_NOT_FOUND
        elif resolved_f or resolved_k:
            status = AccountProcessStatus.ACCOUNT_RESOLVED
        else:
            status = AccountProcessStatus.ACCOUNT_SKIPPED_EXISTING

        return AccountResolveResult(
            row_index=row.row_index,
            sheet_name=row.sheet_name,
            ward=ward,
            unit_name=unit_name,
            doc_code=doc_code,
            kekhai_username=resolved_f,
            pheduyet_username=resolved_k,
            status=status,
            note=" | ".join(notes),
            timestamp=timestamp,
        )
