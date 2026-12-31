"""Regression tests for v2.2.9:
1. Admin login wait MUST pump Playwright Sync via wait_for_timeout + live window.location.href
   (never freeze 180s on stale cached page.url!) and detect login completion on another tab.
2. Optional Admin auto-login fills + verifies username/password once (never loops into lockout)
   and masks password in logs.
3. Role dropdown virtual-scroll + stale-row guard + batch prefetch cuts dropdown flips to 3 total.
4. RunConfig serializes admin_username & admin_password cleanly (defaulting to blank).
"""
import logging
from unittest.mock import MagicMock

from src.account_models import AccountPrefix, AccountRow, WebAccountStatus, WebUserRow
from src.account_workflow import AccountWorkflowEngine
from src.admin_web_driver import AdminWebDriver
from src.logger_setup import SecretMaskingFilter
from src.models import RunConfig


def test_admin_login_wait_pumps_playwright_and_uses_live_location_href():
    """CRITICAL regression for the 180s freeze: even when cached page.url is frozen on Keycloak,
    evaluate('() => window.location.href') + wait_for_timeout() detects completion immediately!
    """
    live_urls = iter([
        "https://sso.dcs.vn/realms/vtvl/protocol/openid-connect/auth?client_id=vtvl",
        "https://sso.dcs.vn/realms/vtvl/protocol/openid-connect/auth?client_id=vtvl",
        "https://kekhaivtvl.dcs.vn/nguoi-dung",
        "https://kekhaivtvl.dcs.vn/nguoi-dung",
    ])
    last_url = {"v": "https://kekhaivtvl.dcs.vn/nguoi-dung"}

    def fake_eval(_js):
        last_url["v"] = next(live_urls, last_url["v"])
        return last_url["v"]

    fake_page = MagicMock()
    # Intentionally stale cached page.url!
    fake_page.url = "https://sso.dcs.vn/realms/vtvl/protocol/openid-connect/auth?stale=1"
    fake_page.is_closed.return_value = False
    fake_page.evaluate.side_effect = fake_eval
    pwd_loc = MagicMock()
    pwd_loc.count.return_value = 0
    fake_page.locator.return_value = pwd_loc

    fake_ctx = MagicMock()
    fake_ctx.pages = [fake_page]
    fake_browser = MagicMock()
    fake_browser.contexts = [fake_ctx]

    drv = AdminWebDriver(cdp_url="http://127.0.0.1:9222", logger=logging.getLogger("test_v229_pump"))
    drv._browser = fake_browser
    drv._context = fake_ctx
    drv._page = fake_page

    drv._wait_for_admin_login_if_needed(wait_login_sec=10)
    # MUST have called wait_for_timeout() to pump Playwright's Sync greenlet!
    assert fake_page.wait_for_timeout.call_count >= 2


def test_admin_auto_login_submits_once_and_masks_secret():
    masker = SecretMaskingFilter()
    drv = AdminWebDriver(
        cdp_url="http://127.0.0.1:9222",
        logger=logging.getLogger("test_v229_autologin"),
        masker=masker,
        admin_username="admin_test_user",
        admin_password="SuperSecretTest#99",
    )
    # Password MUST be registered immediately in SecretMasker!
    assert "SuperSecretTest#99" not in masker.mask_text("Trying password SuperSecretTest#99 now")

    submitted = {"done": False, "clicks": 0}
    u_loc = MagicMock()
    u_loc.is_visible.return_value = True
    u_loc.input_value.return_value = "admin_test_user"
    p_loc = MagicMock()
    p_loc.is_visible.return_value = True
    p_loc.input_value.return_value = "SuperSecretTest#99"
    s_loc = MagicMock()
    s_loc.is_visible.return_value = True

    def on_click(**_kw):
        submitted["done"] = True
        submitted["clicks"] += 1

    s_loc.click.side_effect = on_click

    fake_page = MagicMock()
    fake_page.is_closed.return_value = False
    fake_page.evaluate.side_effect = lambda _js: (
        "https://kekhaivtvl.dcs.vn/nguoi-dung"
        if submitted["done"]
        else "https://sso.dcs.vn/realms/vtvl/protocol/openid-connect/auth"
    )
    pwd_loc = MagicMock()
    pwd_loc.count.return_value = 0
    fake_page.locator.return_value = pwd_loc

    def fake_first_visible(_root, cands):
        joined = " ".join(cands)
        if "#username" in joined:
            return u_loc
        if "#password" in joined:
            return p_loc
        if "#kc-login" in joined:
            return s_loc
        return None

    drv._page = fake_page
    drv._browser = MagicMock(contexts=[MagicMock(pages=[fake_page])])
    drv._first_visible = fake_first_visible

    drv._wait_for_admin_login_if_needed(wait_login_sec=5)
    assert submitted["clicks"] == 1


def test_batch_prefetch_and_resolve_minimizes_role_dropdown_switches():
    drv = AdminWebDriver(cdp_url="http://127.0.0.1:9222", logger=logging.getLogger("test_v229_batch"))
    role_switches = []
    cur_role = {"v": "all"}

    def fake_select_role(rk: str) -> bool:
        if cur_role["v"] != rk:
            role_switches.append(rk)
            cur_role["v"] = rk
        return True

    def fake_search(query: str, expected_prefix=None):
        if cur_role["v"] == "pheduyet":
            if "hai" in query.lower():
                return [
                    WebUserRow(
                        full_name="Bí thư Đảng ủy phường Hai Bà Trưng",
                        username="pheduyet_demo_hbt",
                        organization="Đảng ủy phường Hai Bà Trưng",
                        status_raw="Đang hoạt động",
                        status=WebAccountStatus.ACTIVE,
                    )
                ]
            return [
                WebUserRow(
                    full_name="Bí thư Đảng ủy xã Bình Minh",
                    username="pheduyet_demo_bm",
                    organization="Đảng ủy xã Bình Minh",
                    status_raw="Đang hoạt động",
                    status=WebAccountStatus.ACTIVE,
                )
            ]
        if "hai" in query.lower():
            return [
                WebUserRow(
                    full_name="Ủy ban Mặt trận Tổ quốc Việt Nam phường Hai Bà Trưng",
                    username="kekhai_demo_hbt_mttq",
                    organization="Ủy ban Mặt trận Tổ quốc Việt Nam phường Hai Bà Trưng",
                    status_raw="Đang hoạt động",
                    status=WebAccountStatus.ACTIVE,
                )
            ]
        return [
            WebUserRow(
                full_name="Ủy ban Mặt trận Tổ quốc Việt Nam xã Bình Minh",
                username="kekhai_demo_bm_mttq",
                organization="Ủy ban Mặt trận Tổ quốc Việt Nam xã Bình Minh",
                status_raw="Đang hoạt động",
                status=WebAccountStatus.ACTIVE,
            )
        ]

    drv.select_role_filter = fake_select_role
    drv.search_users = fake_search

    rows = [
        AccountRow(
            row_index=3,
            sheet_name="DS",
            ward="Phường Hai Bà Trưng",
            unit_name="Ủy ban Mặt trận Tổ quốc Việt Nam phường Hai Bà Trưng",
            doc_code="MT-T01X00001.00",
        ),
        AccountRow(
            row_index=4,
            sheet_name="DS",
            ward="Xã Bình Minh",
            unit_name="Ủy ban Mặt trận Tổ quốc Việt Nam xã Bình Minh",
            doc_code="MT-T01X00002.00",
        ),
    ]

    drv.prefetch_pheduyet_for_wards([r.ward for r in rows])
    res1 = drv.resolve_accounts_for_row(rows[0], use_secretary=True, reset_role_filter=False)
    res2 = drv.resolve_accounts_for_row(rows[1], use_secretary=True, reset_role_filter=False)

    assert res1.kekhai_username == "kekhai_demo_hbt_mttq"
    assert res1.pheduyet_username == "pheduyet_demo_hbt"
    assert res2.kekhai_username == "kekhai_demo_bm_mttq"
    assert res2.pheduyet_username == "pheduyet_demo_bm"
    # Only 2 dropdown switches total (pheduyet once, then kekhai once) for BOTH rows!
    assert role_switches == ["pheduyet", "kekhai"]


def test_run_config_admin_credentials_default_blank_and_roundtrip():
    default_cfg = RunConfig()
    assert default_cfg.admin_username == ""
    assert default_cfg.admin_password == ""

    custom = RunConfig.from_dict({
        "admin_username": "demo_admin",
        "admin_password": "DemoPassword123",
    })
    assert custom.admin_username == "demo_admin"
    assert custom.admin_password == "DemoPassword123"
    assert custom.to_dict()["admin_username"] == "demo_admin"
