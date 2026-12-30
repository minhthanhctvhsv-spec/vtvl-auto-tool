"""Data models for Mode 1 (temp password retrieval, password change, org/account lookup) and Excel matcher."""
from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from typing import List, Optional


class AccountPrefix(str, Enum):
    KEKHAI = "kekhai"
    PHEDUYET = "pheduyet"
    OTHER = "other"


class WebAccountStatus(str, Enum):
    ACTIVE = "ACTIVE"
    MUST_CHANGE = "MUST_CHANGE"
    INACTIVE = "INACTIVE"
    UNKNOWN = "UNKNOWN"


class AccountProcessStatus(str, Enum):
    SUCCESS = "SUCCESS"
    SKIPPED_NO_FORCE_CHANGE = "SKIPPED_NO_FORCE_CHANGE"
    SKIPPED_ALREADY_DONE = "SKIPPED_ALREADY_DONE"
    SKIPPED_INACTIVE = "SKIPPED_INACTIVE"
    SKIPPED_MUST_CHANGE = "SKIPPED_MUST_CHANGE"
    SKIPPED_PREFIX_MISMATCH = "SKIPPED_PREFIX_MISMATCH"
    DRY_RUN = "DRY_RUN"
    LOGIN_FAILED = "LOGIN_FAILED"
    CHANGE_FAILED = "CHANGE_FAILED"
    PASSWORD_EXHAUSTED = "PASSWORD_EXHAUSTED"
    NOT_FOUND = "NOT_FOUND"
    AMBIGUOUS_MATCH = "AMBIGUOUS_MATCH"
    WEB_ERROR = "WEB_ERROR"
    EXCEL_WRITE_FAILED = "EXCEL_WRITE_FAILED"
    ORG_CODE_UPDATED = "ORG_CODE_UPDATED"
    ORG_CODE_NOT_FOUND = "ORG_CODE_NOT_FOUND"
    ORG_CODE_AMBIGUOUS = "ORG_CODE_AMBIGUOUS"
    ORG_CODE_SKIPPED_EXISTING = "ORG_CODE_SKIPPED_EXISTING"
    ACCOUNT_RESOLVED = "ACCOUNT_RESOLVED"
    ACCOUNT_NOT_FOUND = "ACCOUNT_NOT_FOUND"
    ACCOUNT_AMBIGUOUS = "ACCOUNT_AMBIGUOUS"
    ACCOUNT_SKIPPED_EXISTING = "ACCOUNT_SKIPPED_EXISTING"
    ERROR = "ERROR"


class OrgLookupStatus(str, Enum):
    FOUND = "ORG_CODE_FOUND"
    NOT_FOUND = "ORG_CODE_NOT_FOUND"
    AMBIGUOUS = "ORG_CODE_AMBIGUOUS"
    ERROR = "ORG_CODE_ERROR"


class KeycloakScreen(str, Enum):
    LOGIN = "LOGIN"
    UPDATE_PASSWORD = "UPDATE_PASSWORD"
    DASHBOARD = "DASHBOARD"
    UNKNOWN = "UNKNOWN"


class DesktopAuthScreen(str, Enum):
    LOGIN = "LOGIN"
    FORCE_CHANGE_PASSWORD = "FORCE_CHANGE_PASSWORD"
    DASHBOARD = "DASHBOARD"
    LOCKED = "LOCKED"
    UNKNOWN = "UNKNOWN"


def detect_prefix(username: str) -> AccountPrefix:
    u = (username or "").strip().casefold()
    if u.startswith("kekhai_") or u.startswith("kekhai"):
        return AccountPrefix.KEKHAI
    if u.startswith("pheduyet_") or u.startswith("pheduyet"):
        return AccountPrefix.PHEDUYET
    return AccountPrefix.OTHER


def parse_web_status(raw_text: str) -> WebAccountStatus:
    norm = " ".join((raw_text or "").split()).strip().casefold()
    if not norm:
        return WebAccountStatus.UNKNOWN
    if "ngừng" in norm or "ngung" in norm or "khóa" in norm or "khoa" in norm:
        return WebAccountStatus.INACTIVE
    if "phải đổi" in norm or "phai doi" in norm or "đổi mật khẩu" in norm:
        return WebAccountStatus.MUST_CHANGE
    if "hoạt động" in norm or "hoat dong" in norm or "đang dùng" in norm:
        return WebAccountStatus.ACTIVE
    return WebAccountStatus.UNKNOWN


class NotLoggedInError(RuntimeError):
    """Raised when Admin Chrome Debug (9222) is still at the login page."""


class ExcelWriteAbortError(RuntimeError):
    """Raised when persisting a one-time temp password to Excel fails (modal MUST stay open!)."""


class AdminWebError(RuntimeError):
    """Raised when Admin web interaction (/nguoi-dung or /to-chuc) fails."""


@dataclass
class WebUserRow:
    full_name: str
    username: str
    organization: str
    status_raw: str
    status: WebAccountStatus
    row_index_in_table: int = 0


@dataclass
class OrgInfo:
    org_code: str = ""
    org_name: str = ""
    parent_org: str = ""
    region: str = ""


@dataclass
class OrgLookupResult:
    status: OrgLookupStatus
    org_code: str = ""
    org_name: str = ""
    parent_org: str = ""
    region: str = ""
    note: str = ""
    candidates_count: int = 0


@dataclass
class AccountRow:
    """One row from the local Excel account workbook."""
    row_index: int
    sheet_name: str
    stt: str = ""
    ward: str = ""
    unit_name: str = ""
    doc_code: str = ""
    file_name: str = ""
    kekhai_username: str = ""
    kekhai_password: str = ""
    pheduyet_username: str = ""
    pheduyet_password: str = ""
    target_new_password: str = ""
    bot_status: str = ""
    bot_applied_password: str = ""
    bot_error_note: str = ""
    bot_timestamp: str = ""
    bt_bot_status: str = ""
    bt_bot_applied_password: str = ""
    bt_bot_error_note: str = ""
    bt_bot_timestamp: str = ""
    web_status: str = ""
    web_note: str = ""
    web_timestamp: str = ""

    @property
    def effective_kekhai_password(self) -> str:
        # Never fall back to unapplied target_new_password (column J) as a live password!
        return (self.bot_applied_password or self.kekhai_password).strip()

    @property
    def effective_pheduyet_password(self) -> str:
        # Never fall back to unapplied target_new_password (column J) as a live password!
        return (self.bt_bot_applied_password or self.pheduyet_password).strip()


@dataclass
class TempPwdTarget:
    """A single unique account scheduled for temp password reset on /nguoi-dung."""
    username: str
    account_type: str  # "kekhai" | "pheduyet"
    row_indices: List[int] = field(default_factory=list)
    ward: str = ""
    unit_name: str = ""
    sheet_name: str = ""


@dataclass
class TempPwdOutcome:
    username: str
    account_type: str
    row_indices: List[int]
    sheet_name: str
    status: AccountProcessStatus
    temp_password: str = ""
    note: str = ""
    timestamp: str = ""


@dataclass
class PasswordChangeAccount:
    row_index: int
    row_indices: List[int]
    sheet_name: str
    username: str
    account_type: str  # "kekhai" | "pheduyet"
    current_password: str
    target_new_password: str
    ward: str = ""
    unit_name: str = ""
    existing_status: str = ""


@dataclass
class PasswordChangeResult:
    row_index: int
    row_indices: List[int]
    sheet_name: str
    username: str
    account_type: str  # "kekhai" | "pheduyet"
    status: AccountProcessStatus
    applied_password: str = ""
    error_note: str = ""
    timestamp: str = ""
    attempts: int = 0


@dataclass
class AccountResolveResult:
    row_index: int
    sheet_name: str
    ward: str = ""
    unit_name: str = ""
    doc_code: str = ""
    kekhai_username: str = ""
    pheduyet_username: str = ""
    status: AccountProcessStatus = AccountProcessStatus.ACCOUNT_SKIPPED_EXISTING
    note: str = ""
    timestamp: str = ""


class MatchStatus(str, Enum):
    MATCHED = "MATCHED"
    MISSING_EXCEL = "MISSING_EXCEL"
    DUPLICATE_EXCEL = "DUPLICATE_EXCEL"
    MISSING_DOC_CODE = "MISSING_DOC_CODE"
    MISSING_CREDENTIALS = "MISSING_CREDENTIALS"
    EXTRA_EXCEL = "EXTRA_EXCEL"
    NO_CODE_EXCEL = "NO_CODE_EXCEL"


@dataclass
class MatchItem:
    status: MatchStatus
    row_index: Optional[int] = None
    ward: str = ""
    unit_name: str = ""
    doc_code: str = ""
    kekhai_username: str = ""
    kekhai_password: str = ""
    pheduyet_username: str = ""
    pheduyet_password: str = ""
    excel_files: List[str] = field(default_factory=list)
    materialized_folder: str = ""
    note: str = ""


@dataclass
class MatchReport:
    account_excel_path: str
    excel_source_dir: str
    use_secretary: bool
    matched: List[MatchItem] = field(default_factory=list)
    missing_excel: List[MatchItem] = field(default_factory=list)
    duplicate_excel: List[MatchItem] = field(default_factory=list)
    missing_doc_code: List[MatchItem] = field(default_factory=list)
    missing_credentials: List[MatchItem] = field(default_factory=list)
    extra_excel: List[MatchItem] = field(default_factory=list)
    no_code_excel: List[MatchItem] = field(default_factory=list)

    @property
    def total_rows_checked(self) -> int:
        return (
            len(self.matched)
            + len(self.missing_excel)
            + len(self.duplicate_excel)
            + len(self.missing_doc_code)
            + len(self.missing_credentials)
        )

    @property
    def summary_text(self) -> str:
        return (
            f"Khớp: {len(self.matched)} | Thiếu file Excel: {len(self.missing_excel)} | "
            f"Trùng ≥2 file: {len(self.duplicate_excel)} | Thiếu Mã/TK-MK: "
            f"{len(self.missing_doc_code) + len(self.missing_credentials)} | "
            f"File Excel dư/không mã: {len(self.extra_excel) + len(self.no_code_excel)}"
        )
