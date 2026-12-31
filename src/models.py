"""Data models for units, validation, runtime state, and configuration."""
from dataclasses import dataclass, field, asdict
from typing import Dict, List, Optional, Any

from .constants import (
    AppMode,
    DEFAULT_ADMIN_CDP_URL,
    DEFAULT_CDP_PORT,
    DEFAULT_DESKTOP_EXE,
    DEFAULT_EXPLANATION_TEXT,
    DEFAULT_PERIOD_LABEL,
    DEFAULT_RETURN_REASON,
    DEFAULT_WEB_URL,
    PackagingGroup,
    UnitStatus,
)


@dataclass
class Credentials:
    username: str
    password: str


@dataclass
class ExcelMetadata:
    file_path: str
    file_name: str
    sheet_names: List[str]
    unit_name: str
    period_text: str
    a1_row_count: int = 0
    d2_row_count: int = 0


@dataclass
class UnitInput:
    folder_path: str
    folder_name: str
    unit_code: str
    secretary_creds: Credentials
    unit_creds: Credentials
    excel_meta: ExcelMetadata
    upper_secretary_creds: Optional[Credentials] = None


@dataclass
class ValidationIssue:
    folder_name: str
    folder_path: str
    message: str
    detail: Optional[str] = None


@dataclass
class UnitState:
    unit_code: str
    folder_name: str
    folder_path: str
    unit_name: str = ""
    excel_file: str = ""
    excel_period: str = ""
    secretary_user: str = ""
    upper_secretary_user: str = ""
    unit_user: str = ""
    start_time: str = ""
    end_time: str = ""
    overall_status: str = UnitStatus.PENDING.value
    current_step: str = ""
    completed_steps: List[str] = field(default_factory=list)
    receipt_number: str = ""
    profile_version: str = ""
    commune_name: str = ""
    packaging_group: str = PackagingGroup.UNKNOWN.value
    status_upper_return: str = ""
    status_return: str = "Chưa xử lý"
    status_import: str = "Chưa xử lý"
    status_submit: str = "Chưa xử lý"
    status_approve: str = "Chưa xử lý"
    status_package: str = "Chưa xử lý"
    error_message: str = ""
    error_detail: Optional[Dict[str, Any]] = None
    screenshot_path: str = ""
    updated_at: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "UnitState":
        valid_fields = {f.name for f in cls.__dataclass_fields__.values()}
        filtered = {k: v for k, v in data.items() if k in valid_fields}
        return cls(**filtered)


@dataclass
class RunConfig:
    data_root_dir: str = ""
    report_root_dir: str = ""
    web_url: str = DEFAULT_WEB_URL
    desktop_exe_path: str = DEFAULT_DESKTOP_EXE
    period_label: str = DEFAULT_PERIOD_LABEL
    return_reason: str = DEFAULT_RETURN_REASON
    explanation_text: str = DEFAULT_EXPLANATION_TEXT
    cdp_port: int = DEFAULT_CDP_PORT
    action_timeout_sec: int = 60
    sync_timeout_sec: int = 240
    import_timeout_sec: int = 240
    max_retries: int = 3
    retry_delay_sec: int = 6
    watch_interval_sec: int = 5
    folder_stability_sec: int = 8
    headless_web: bool = False
    use_installed_chrome: bool = True
    continue_on_unit_error: bool = True
    pipeline_parallel: bool = False
    use_secretary_account: bool = True
    # v2.1.0 hierarchy selector: 2 = 2 cấp (1 TK Bí thư + 1 TK Nhập liệu), 3 = 3 cấp (2 TK Bí thư + 1 TK Nhập liệu)
    hierarchy_levels: int = 2
    upper_secretary_line: str = ""
    # v2.0.0 unified 3-mode + local Excel account setup settings
    app_mode: str = AppMode.DATA_ENTRY.value
    # v2.2.2 Mode 2 input source: "FOLDER" (DU_LIEU chuẩn) or "EXCEL" (Excel TK/MK + Thư mục file kê khai)
    data_entry_input_source: str = "FOLDER"
    # v2.2.7 Dedicated staging folder for Excel / Mode 3 materialization (never pollutes user's custom DU_LIEU folder!)
    excel_staging_dir: str = ""
    account_excel_path: str = ""
    account_sheet_name: str = ""
    excel_source_dir: str = ""
    filter_ward: str = ""
    retry_failed_accounts: bool = False
    dry_run_accounts: bool = False
    must_change_reset: bool = False
    admin_cdp_url: str = DEFAULT_ADMIN_CDP_URL
    admin_username: str = ""
    admin_password: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "RunConfig":
        valid_fields = {f.name for f in cls.__dataclass_fields__.values()}
        filtered = {k: v for k, v in data.items() if k in valid_fields}
        # Normalize hierarchy_levels strictly to 2 or 3 (1-tier removed in v2.1.0)
        hl = filtered.get("hierarchy_levels", 2)
        filtered["hierarchy_levels"] = 3 if str(hl).strip() in ("3", "3_CAP") else 2
        filtered["use_secretary_account"] = True
        src_mode = str(filtered.get("data_entry_input_source", "FOLDER") or "FOLDER").strip().upper()
        filtered["data_entry_input_source"] = "EXCEL" if src_mode == "EXCEL" else "FOLDER"
        return cls(**filtered)


class AutomationError(Exception):
    """Base error that halts the entire automation tool immediately."""

    def __init__(
        self,
        message: str,
        step: str = "",
        detail: Optional[Dict[str, Any]] = None,
        screenshot_path: str = "",
    ):
        super().__init__(message)
        self.message = message
        self.step = step
        self.detail = detail or {}
        self.screenshot_path = screenshot_path


class EmergencyStopError(Exception):
    """Raised when the user triggers Emergency Stop."""


class NetworkError(AutomationError):
    """Transient network failure that can be retried within configured limits."""


class SessionExpiredError(AutomationError):
    """Web session expired or Desktop App auto-locked (15-min lock screen)."""
