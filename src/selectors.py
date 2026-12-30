"""Centralized, multi-strategy UI selectors for VTVL Web App and Desktop App (WebView2).

All selectors can be overridden without editing Python code by placing a
`selectors_override.json` file next to `config.json`.
"""
import json
from pathlib import Path
from typing import Any, Dict, List

DEFAULT_SELECTORS: Dict[str, Any] = {
    "web": {
        "login": {
            "username": [
                'input[name="username"]',
                'input[autocomplete="username"]',
                'input[placeholder*="Tên đăng nhập" i]',
                'input[placeholder*="Tài khoản" i]',
                'input[type="text"]',
            ],
            "password": [
                'input[name="password"]',
                'input[type="password"]',
                'input[placeholder*="Mật khẩu" i]',
            ],
            "submit_btn": [
                'button[type="submit"]',
                'button:has-text("Đăng nhập")',
            ],
            "logout_btn": [
                'button:has-text("Đăng xuất")',
                'a:has-text("Đăng xuất")',
                '[role="menuitem"]:has-text("Đăng xuất")',
            ],
            "user_menu": [
                'header button[aria-haspopup]',
                '[data-testid="user-menu"]',
                'header [class*="user"]',
                'header [class*="avatar"]',
            ],
        },
        "nav": {
            "returned_packages": [
                'a:has-text("Gói hồ sơ bị trả lại")',
                'button:has-text("Gói hồ sơ bị trả lại")',
                'nav :text("Gói hồ sơ bị trả lại")',
            ],
            "approval_queue": [
                'a:has-text("Hàng chờ phê duyệt")',
                'button:has-text("Hàng chờ phê duyệt")',
                'nav :text("Hàng chờ phê duyệt")',
            ],
            "org_tree": [
                'a:has-text("Cây tổ chức")',
                'button:has-text("Cây tổ chức")',
                'nav :text("Cây tổ chức")',
            ],
        },
        "common": {
            "search_input": [
                'input[placeholder*="Tìm" i]',
                'input[type="search"]',
                'input[placeholder*="Mã" i]',
            ],
            "dialog": [
                '[role="dialog"]',
                '.modal',
                '[class*="modal"]',
                '[class*="dialog"]',
            ],
            "reason_textarea": [
                '[role="dialog"] textarea',
                'textarea[placeholder*="Lý do" i]',
                'textarea[placeholder*="Giải trình" i]',
                'textarea',
            ],
            "view_package_btn": [
                'button:has-text("Xem gói")',
                'button:has-text("Xem chi tiết")',
            ],
            "return_package_btn": [
                'button:has-text("Trả lại toàn gói")',
                'button:has-text("Trả lại xuống cấp dưới")',
                'button:has-text("Trả lại gói")',
                'button:has-text("Trả lại")',
            ],
            "confirm_return_btn": [
                '[role="dialog"] button:has-text("Trả lại gói")',
                '[role="dialog"] button:has-text("Xác nhận")',
                '[role="dialog"] button:has-text("Trả lại")',
            ],
            "approve_package_btn": [
                'button:has-text("Phê duyệt toàn gói")',
                'button:has-text("Phê duyệt gói")',
                'button:has-text("Phê duyệt")',
            ],
            "confirm_approve_btn": [
                '[role="dialog"] button:has-text("Phê duyệt gói")',
                '[role="dialog"] button:has-text("Phê duyệt")',
                '[role="dialog"] button:has-text("Xác nhận")',
            ],
            "package_resubmit_btn": [
                'button:has-text("Đóng gói và giao nộp lại")',
                'button:has-text("Giao nộp lại cả gói")',
                'button:has-text("Đóng gói và gửi lên cấp trên")',
                'button:has-text("Đóng gói và giao nộp lên cấp trên")',
            ],
            "confirm_package_btn": [
                '[role="dialog"] button:has-text("Giao nộp lại")',
                '[role="dialog"] button:has-text("Giao nộp gói")',
                '[role="dialog"] button:has-text("Xác nhận")',
            ],
            "sub_packages_tab": [
                'button:has-text("Gói con / Hồ sơ")',
                '[role="tab"]:has-text("Gói con")',
            ],
        },
    },
    "desktop": {
        "server_setup": {
            "server_input": [
                'input[placeholder*="kekhaivtvl" i]',
                'input[placeholder*="máy chủ" i]',
                'input[type="url"]',
            ],
            "save_server_btn": [
                'button:has-text("Lưu")',
                'button:has-text("Tiếp tục")',
                'button:has-text("Kết nối")',
            ],
        },
        "login": {
            "username": [
                'input[name="username"]',
                'input[placeholder*="Tên đăng nhập" i]',
                'input[placeholder*="Tài khoản" i]',
                'input[type="text"]',
            ],
            "password": [
                'input[name="password"]',
                'input[type="password"]',
                'input[placeholder*="Mật khẩu" i]',
            ],
            "submit_btn": [
                'button[type="submit"]',
                'button:has-text("Đăng nhập")',
            ],
            "unlock_btn": [
                'button:has-text("Mở khóa")',
                'button:has-text("Đăng nhập")',
            ],
            "logout_btn": [
                'button:has-text("Đăng xuất")',
                'a:has-text("Đăng xuất")',
                '[role="menuitem"]:has-text("Đăng xuất")',
            ],
        },
        "period_select": {
            "period_dropdown": [
                'select',
                '[role="combobox"]',
                'button:has-text("Kỳ")',
            ],
            "enter_work_btn": [
                'button:has-text("Vào làm việc")',
            ],
            "create_profile_btn": [
                'button:has-text("Tạo hồ sơ")',
            ],
        },
        "nav": {
            "sync_data": [
                'a:has-text("Đồng bộ dữ liệu")',
                'button:has-text("Đồng bộ dữ liệu")',
                'nav :text("Đồng bộ dữ liệu")',
            ],
            "input_09_forms": [
                'a:has-text("Nhập 09 biểu")',
                'button:has-text("Nhập 09 biểu")',
                'nav :text("Nhập 09 biểu")',
            ],
            "import_excel": [
                'a:has-text("Nhập từ Excel")',
                'button:has-text("Nhập từ Excel")',
                'nav :text("Nhập từ Excel")',
            ],
            "check_and_send": [
                'a:has-text("Kiểm tra và gửi")',
                'button:has-text("Kiểm tra và gửi")',
                'nav :text("Kiểm tra và gửi")',
            ],
            "submit_profile": [
                'a:has-text("Giao nộp hồ sơ")',
                'button:has-text("Giao nộp hồ sơ")',
                'nav :text("Giao nộp hồ sơ")',
            ],
        },
        "actions": {
            "pull_from_server_btn": [
                'button:has-text("Cập nhật từ máy chủ")',
            ],
            "select_all_checkbox": [
                'thead input[type="checkbox"]',
                'table thead th:first-child input[type="checkbox"]',
                '[role="columnheader"] input[type="checkbox"]',
                '[role="columnheader"] [role="checkbox"]',
            ],
            "delete_rows_btn": [
                'button:has-text("Xóa dòng")',
            ],
            "confirm_delete_btn": [
                '[role="dialog"] button:has-text("Xóa")',
                '[role="dialog"] button:has-text("Xác nhận")',
            ],
            "file_input": [
                'input[type="file"]',
            ],
            "choose_excel_btn": [
                'button:has-text("Chọn tệp")',
                'button:has-text("Chọn file")',
            ],
            "validate_excel_btn": [
                'button:has-text("Kiểm tra tệp")',
                'button:has-text("Kiểm tra")',
            ],
            "commit_excel_btn": [
                'button:has-text("Kết chuyển vào hồ sơ")',
                'button:has-text("Kết chuyển")',
            ],
            "check_all_data_btn": [
                'button:has-text("Kiểm tra toàn bộ dữ liệu")',
            ],
            "submit_profile_btn": [
                'button:has-text("Giao nộp hồ sơ kê khai")',
                'button:has-text("Giao nộp hồ sơ")',
            ],
            "confirm_submit_btn": [
                '[role="dialog"] button:has-text("Giao nộp")',
                '[role="dialog"] button:has-text("Xác nhận")',
            ],
        },
    },
}


def load_selectors(override_path: Path | None = None) -> Dict[str, Any]:
    from .constants import get_app_base_dir

    path = override_path or (get_app_base_dir() / "selectors_override.json")
    data = json.loads(json.dumps(DEFAULT_SELECTORS))
    if path.exists():
        try:
            with open(path, "r", encoding="utf-8") as f:
                override = json.load(f)
            _deep_merge(data, override)
        except Exception:
            pass
    return data


def _deep_merge(base: Dict[str, Any], override: Dict[str, Any]) -> None:
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            _deep_merge(base[k], v)
        else:
            base[k] = v


def selector_list(cfg: Dict[str, Any], *keys: str) -> List[str]:
    cur: Any = cfg
    for k in keys:
        cur = cur.get(k, {})
    return cur if isinstance(cur, list) else []
