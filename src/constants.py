"""Constants, sheet specifications, step definitions, and defaults for VTVL Automation Tool."""
import os
import sys
from enum import Enum
from pathlib import Path

APP_TITLE = "VTVL Auto Tool — Tự động hóa xử lý hồ sơ kê khai VTVL"
APP_VERSION = "2.2.10"
GITHUB_REPO = "minhthanhctvhsv-spec/vtvl-auto-tool"
GITHUB_RELEASES_API = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
DEFAULT_ADMIN_USERS_URL = "https://kekhaivtvl.dcs.vn/nguoi-dung"
DEFAULT_ADMIN_ORG_TREE_URL = "https://kekhaivtvl.dcs.vn/to-chuc"
DEFAULT_ADMIN_CDP_URL = "http://127.0.0.1:9222"


class AppMode(str, Enum):
    ACCOUNT_SETUP = "ACCOUNT_SETUP"  # 1. Lấy & đổi TK/MK
    DATA_ENTRY = "DATA_ENTRY"        # 2. Nhập liệu
    FULL_PIPELINE = "FULL_PIPELINE"  # 3. Toàn trình


APP_MODE_LABELS = {
    AppMode.ACCOUNT_SETUP: "1. Lấy & đổi TK/MK",
    AppMode.DATA_ENTRY: "2. Nhập liệu",
    AppMode.FULL_PIPELINE: "3. Toàn trình",
}


def get_app_base_dir() -> Path:
    """Return the root folder containing config.json / DU_LIEU / BAO_CAO (supports PyInstaller .exe)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_asset_path(filename: str) -> Path:
    """Locate a bundled asset (e.g. vtvl_logo.png / vtvl_logo.ico) in dev or frozen PyInstaller mode."""
    candidates = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "assets" / filename)
    base = get_app_base_dir()
    candidates.append(base / "assets" / filename)
    candidates.append(base / "_internal" / "assets" / filename)
    for cand in candidates:
        if cand.exists():
            return cand
    return candidates[0]


def detect_default_desktop_exe() -> str:
    """Auto-detect Kê khai VTVL desktop app path for the current Windows user."""
    local_app = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    candidates = [
        Path(local_app) / "Kê khai VTVL" / "vtvl-desktop.exe",
        Path(local_app) / "Programs" / "Kê khai VTVL" / "vtvl-desktop.exe",
        Path(r"C:\Program Files\Kê khai VTVL\vtvl-desktop.exe"),
        Path(r"C:\Program Files (x86)\Kê khai VTVL\vtvl-desktop.exe"),
    ]
    for p in candidates:
        if p.exists():
            return str(p)
    return str(candidates[0])


DEFAULT_WEB_URL = "https://kekhaivtvl.dcs.vn/"
DEFAULT_DESKTOP_EXE = detect_default_desktop_exe()
DEFAULT_PERIOD_LABEL = "Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026"
DEFAULT_RETURN_REASON = "Đề nghị đơn vị rà soát, chỉnh sửa và kê khai lại hồ sơ."
DEFAULT_EXPLANATION_TEXT = "Đề nghị đơn vị rà soát, chỉnh sửa và kê khai lại hồ sơ."
DEFAULT_CDP_PORT = 9222

# Required single merged text file inside each unit subfolder (3 lines: Bí thư TK|MK, Đơn vị TK|MK, Mã đơn vị)
FILE_UNIT_INFO_DEFAULT = "thong_tin.txt"
FILE_TKMK_BI_THU = "tkmk_bi_thu.txt"
FILE_TKMK_NHAP_LIEU = "tkmk_nhap_lieu.txt"
FILE_MA_DON_VI = "ma_don_vi.txt"

# Required 10 main sheets in each Excel workbook (.xlsx)
REQUIRED_EXCEL_SHEETS = [
    "1. A1_NhiemVu",
    "6. C1_VTVL",
    "2. A2_CongViec",
    "3. B1_KhoiLuong",
    "4. B2_CT_TacDong",
    "7. C2_NangLuc",
    "8. C3_NhuCau",
    "9. D1_NhanLuc",
    "DU_BAO_5_NAM",
    "10. D2_PhuongAn",
]

# Optional sheets allowed without warning
OPTIONAL_EXCEL_SHEETS = [
    "HUONG_DAN",
    "DM",
    "5. B2_TongHop",
    "B2_TongHop",
]

# Strict reverse dependency deletion order for Step 5
DELETE_FORM_ORDER = [
    {"key": "D2", "labels": ["D2", "10. D2", "D2 – Phương án", "D2_PhuongAn"], "optional_delete": False},
    {"key": "DU_BAO", "labels": ["Dự báo", "DU_BAO", "Dự báo 2027", "Dự báo 5 năm"], "optional_delete": False},
    {"key": "D1", "labels": ["D1", "9. D1", "D1 – Nhân lực", "D1_NhanLuc"], "optional_delete": False},
    {"key": "C3", "labels": ["C3", "8. C3", "C3 – Nhu cầu", "C3_NhuCau"], "optional_delete": False},
    {"key": "C2", "labels": ["C2", "7. C2", "C2 – Bản mô tả", "C2_NangLuc"], "optional_delete": False},
    {"key": "B2_TONG_HOP", "labels": ["B2 tổng hợp", "B2 – Tổng hợp", "5. B2"], "optional_delete": True},
    {"key": "B2_CHI_TIET", "labels": ["B2 chi tiết", "B2 – Chi tiết", "4. B2", "B2_CT"], "optional_delete": False},
    {"key": "B1", "labels": ["B1", "3. B1", "B1 – Khối lượng", "B1_KhoiLuong"], "optional_delete": False},
    {"key": "A2", "labels": ["A2", "2. A2", "A2 – Công việc", "A2_CongViec"], "optional_delete": False},
    {"key": "C1", "labels": ["C1", "6. C1", "C1 – Danh mục VTVL", "C1_VTVL"], "optional_delete": False},
    {"key": "A1", "labels": ["A1", "1. A1", "A1 – Danh mục nhiệm vụ", "A1_NhiemVu"], "optional_delete": False},
]


class WorkflowStep(str, Enum):
    STEP_1_VALIDATE = "STEP_1_VALIDATE"
    STEP_2A_WEB_UPPER_RETURN = "STEP_2A_WEB_UPPER_RETURN"
    STEP_2_WEB_RETURN = "STEP_2_WEB_RETURN"
    STEP_3_DESKTOP_LOGIN = "STEP_3_DESKTOP_LOGIN"
    STEP_4_DESKTOP_SYNC = "STEP_4_DESKTOP_SYNC"
    STEP_5_DESKTOP_DELETE = "STEP_5_DESKTOP_DELETE"
    STEP_6_DESKTOP_IMPORT = "STEP_6_DESKTOP_IMPORT"
    STEP_7_DESKTOP_VERIFY = "STEP_7_DESKTOP_VERIFY"
    STEP_8_DESKTOP_SUBMIT = "STEP_8_DESKTOP_SUBMIT"
    STEP_9_WEB_APPROVE = "STEP_9_WEB_APPROVE"
    STEP_10_WEB_PACKAGE = "STEP_10_WEB_PACKAGE"


ORDERED_STEPS = [
    WorkflowStep.STEP_1_VALIDATE,
    WorkflowStep.STEP_2A_WEB_UPPER_RETURN,
    WorkflowStep.STEP_2_WEB_RETURN,
    WorkflowStep.STEP_3_DESKTOP_LOGIN,
    WorkflowStep.STEP_4_DESKTOP_SYNC,
    WorkflowStep.STEP_5_DESKTOP_DELETE,
    WorkflowStep.STEP_6_DESKTOP_IMPORT,
    WorkflowStep.STEP_7_DESKTOP_VERIFY,
    WorkflowStep.STEP_8_DESKTOP_SUBMIT,
    WorkflowStep.STEP_9_WEB_APPROVE,
    WorkflowStep.STEP_10_WEB_PACKAGE,
]

STEP_DISPLAY_NAMES = {
    WorkflowStep.STEP_1_VALIDATE: "Bước 1: Kiểm tra file & đối chiếu",
    WorkflowStep.STEP_2A_WEB_UPPER_RETURN: "Bước 2A: Trả hồ sơ trên Web (Bí thư Cấp trên)",
    WorkflowStep.STEP_2_WEB_RETURN: "Bước 2: Trả hồ sơ trên Web (Bí thư Cấp dưới)",
    WorkflowStep.STEP_3_DESKTOP_LOGIN: "Bước 3: Đăng nhập Desktop App",
    WorkflowStep.STEP_4_DESKTOP_SYNC: "Bước 4: Đồng bộ từ máy chủ",
    WorkflowStep.STEP_5_DESKTOP_DELETE: "Bước 5: Xóa dữ liệu cũ (11 biểu ngược)",
    WorkflowStep.STEP_6_DESKTOP_IMPORT: "Bước 6: Nhập file Excel & kết chuyển",
    WorkflowStep.STEP_7_DESKTOP_VERIFY: "Bước 7: Kiểm tra dữ liệu & điều kiện gửi",
    WorkflowStep.STEP_8_DESKTOP_SUBMIT: "Bước 8: Giao nộp lại & ghi số biên nhận",
    WorkflowStep.STEP_9_WEB_APPROVE: "Bước 9: Phê duyệt trên Web (Bí thư Cấp dưới)",
    WorkflowStep.STEP_10_WEB_PACKAGE: "Bước 10: Kiểm tra đủ đơn vị nhóm & đóng gói",
}


class UnitStatus(str, Enum):
    PENDING = "PENDING"
    IN_PROGRESS = "IN_PROGRESS"
    FAILED = "FAILED"
    COMPLETED = "COMPLETED"
    STOPPED = "STOPPED"


class PackagingGroup(str, Enum):
    HDND_UBND = "HDND_UBND"      # HĐND + UBND xã -> Khối UBND tỉnh
    DANG_MTTQ = "DANG_MTTQ"      # Đảng ủy + MTTQ xã -> Khối Đảng tỉnh
    UNKNOWN = "UNKNOWN"


PACKAGING_GROUP_LABELS = {
    PackagingGroup.HDND_UBND: "Nhóm HĐND + UBND xã (gửi Khối UBND tỉnh)",
    PackagingGroup.DANG_MTTQ: "Nhóm Đảng ủy + MTTQ xã (gửi Khối Đảng tỉnh)",
    PackagingGroup.UNKNOWN: "Chưa xác định nhóm đóng gói",
}
