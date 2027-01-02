"""PySide6 Windows GUI for VTVL Auto Tool v2.4.0.

Clean pastel-pink Sidebar Architecture:
  - Left Sidebar (~206px): VTVL Logo + v2.4.0 + QUY TRÌNH (0. Chuẩn hóa thô, 1. Đổi TK/MK,
    2. Nhập liệu, 3. Toàn trình) + TIỆN ÍCH (Mở BAO_CAO, KT Web/App, Cài đặt, Cập nhật).
  - Slim Top Header: Page title/subtitle | [2 cấp | 3 cấp] pill | pinned ■ DỪNG KHẨN CẤP.
  - Spacious Data Table + Collapsible Live Log card.
  - Mode 1: Row-level '▷ Chạy dòng chọn' (even SUCCESS rows) & '✕ Bỏ dòng chọn' + context menu.
  - Mode 2: '+ Thêm thủ công' (and right-click '✏ Sửa TK/MK thủ công') with blank-file auto-scan.
  - Page 0: Offline 100%-deterministic Raw Data Normalizer (ZIP / nested ZIP / messy folders).
"""
from __future__ import annotations

import ctypes
import os
import sys
import threading
from pathlib import Path
from typing import Dict, List, Optional, Set

from PySide6.QtCore import QObject, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QColor, QFont, QIcon, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from .account_excel_store import AccountExcelStore, create_account_template_xlsx
from .account_models import AccountProcessStatus, AccountRow, MatchReport
from .account_workflow import AccountSetupSummary, AccountWorkflowEngine
from .config_manager import load_config, save_config
from .constants import (
    APP_TITLE,
    APP_VERSION,
    STEP_DISPLAY_NAMES,
    AppMode,
    UnitStatus,
    WorkflowStep,
    get_app_base_dir,
    get_asset_path,
)
from .desktop_driver import VTVLDesktopDriver
from .excel_matcher import (
    export_match_report_xlsx,
    materialize_du_lieu,
    reconcile_accounts_with_excels,
)
from .gui_dialogs import ManualUnitDialog, Mode1RunSelectedDialog, SettingsDialog
from .logger_setup import get_secret_masker, setup_logger
from .models import EmergencyStopError, RunConfig, UnitInput, UnitState
from .queue_manager import QueueManager
from .raw_normalizer import (
    IgnoredFileRecord,
    RawExportResult,
    RawFileRecord,
    RawNormStatus,
    RawScanResult,
    export_normalized_bundle,
    scan_raw_sources,
    validate_export_selection,
)
from .report_exporter import STATUS_VN, ReportManager
from .state_manager import StateManager
from .updater import (
    ReleaseInfo,
    check_latest_release,
    download_and_stage_update,
    is_newer_version,
    launch_self_update_and_exit_script,
)
from .validator import parse_credentials_line, resolve_data_root, validate_all_folders
from .web_driver import VTVLWebDriver
from .workflow_engine import WorkflowEngine


def _mask_pwd_cell(pwd: str) -> str:
    if not pwd:
        return ""
    return f"•••••• ({len(pwd)})"


def _sync_line_edits(edits: List[QLineEdit]) -> None:
    """Keep mirrored QLineEdits across mode panels synchronized without recursion."""
    guard = {"busy": False}

    def _make_handler(src: QLineEdit):
        def _on_changed(txt: str):
            if guard["busy"]:
                return
            guard["busy"] = True
            try:
                for other in edits:
                    if other is not src and other.text() != txt:
                        other.setText(txt)
            finally:
                guard["busy"] = False
        return _on_changed

    for ed in edits:
        ed.textChanged.connect(_make_handler(ed))


def _sync_checkboxes(boxes: List[QCheckBox]) -> None:
    guard = {"busy": False}

    def _make_handler(src: QCheckBox):
        def _on_toggled(val: bool):
            if guard["busy"]:
                return
            guard["busy"] = True
            try:
                for other in boxes:
                    if other is not src and other.isChecked() != val:
                        other.setChecked(val)
            finally:
                guard["busy"] = False
        return _on_toggled

    for cb in boxes:
        cb.toggled.connect(_make_handler(cb))


class WorkerBridge(QObject):
    log_signal = Signal(str, str)
    state_signal = Signal(object)
    queue_signal = Signal()
    finished_signal = Signal(bool, str)
    preview_done_signal = Signal(object, object)
    preview_excel_done_signal = Signal(object, object, object, str, str, object)
    health_done_signal = Signal(str)
    rescan_done_signal = Signal(object, object)
    update_check_done_signal = Signal(object, str)
    update_progress_signal = Signal(int, int)
    update_download_done_signal = Signal(object, bool, str)
    account_table_refresh_signal = Signal()
    account_op_done_signal = Signal(bool, str)
    match_done_signal = Signal(object, str, object, object, object)
    mode3_batch_ready_signal = Signal(object, str, object)
    status_label_signal = Signal(str)
    raw_scan_done_signal = Signal(object, str)
    raw_export_done_signal = Signal(object, str)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_TITLE} (v{APP_VERSION})")
        self.resize(1380, 860)
        self.setMinimumSize(1120, 680)
        self._load_app_icon()

        self.config: RunConfig = load_config()
        self.bridge = WorkerBridge()
        self.bridge.log_signal.connect(self._append_log)
        self.bridge.state_signal.connect(self._on_unit_state_updated)
        self.bridge.queue_signal.connect(self._refresh_table_from_state)
        self.bridge.finished_signal.connect(self._on_worker_finished)
        self.bridge.preview_done_signal.connect(self._on_preview_done)
        self.bridge.preview_excel_done_signal.connect(self._on_preview_excel_done)
        self.bridge.health_done_signal.connect(self._on_health_done)
        self.bridge.rescan_done_signal.connect(self._on_rescan_done)
        self.bridge.update_check_done_signal.connect(self._on_update_check_done)
        self.bridge.update_progress_signal.connect(self._on_update_progress)
        self.bridge.update_download_done_signal.connect(self._on_update_download_done)
        self.bridge.account_table_refresh_signal.connect(self._reload_account_excel_table)
        self.bridge.account_op_done_signal.connect(self._on_account_op_done)
        self.bridge.match_done_signal.connect(self._on_match_done)
        self.bridge.mode3_batch_ready_signal.connect(self._on_mode3_batch_ready)
        self.bridge.status_label_signal.connect(self.lbl_stats_set_safe)
        self.bridge.raw_scan_done_signal.connect(self._on_raw_scan_done)
        self.bridge.raw_export_done_signal.connect(self._on_raw_export_done)

        # Runtime state
        self._validated_units: List[UnitInput] = []
        self._validated_data_root: str = ""
        self._preview_issues: list = []
        self._excluded_folders: Set[str] = set()
        self._m1_excluded_rows: Set[int] = set()
        self._m1_loaded_rows: List[AccountRow] = []
        self._state_manager: Optional[StateManager] = None
        self._report_manager: Optional[ReportManager] = None
        self._queue_manager: Optional[QueueManager] = None
        self._engine: Optional[WorkflowEngine] = None
        self._account_engine: Optional[AccountWorkflowEngine] = None
        self._worker_thread: Optional[threading.Thread] = None
        self._is_busy = False
        self._updating_now = False
        self._current_mode: AppMode = AppMode.DATA_ENTRY
        self._active_nav_key: str = "DATA_ENTRY"  # "RAW" | "ACCOUNT_SETUP" | "DATA_ENTRY" | "FULL_PIPELINE"
        self._data_entry_source: str = "FOLDER"
        self._hierarchy_levels: int = 2
        self._last_match_report: Optional[MatchReport] = None
        self._log_collapsed: bool = False
        self._last_log_height: int = 175

        # Raw Normalizer (Page 0) state
        self._raw_sources: List[str] = []
        self._raw_records: List[RawFileRecord] = []
        self._raw_ignored: List[IgnoredFileRecord] = []
        self._raw_filter_mode: str = "ALL"  # "ALL" | "OK_WARN" | "CONFLICT_ERR" | "IGNORED"
        self._raw_table_updating: bool = False

        # Secondary settings tucked in clean 2-tab dialog (widgets exposed on MainWindow for full compatibility)
        self._settings_dialog = SettingsDialog(self)
        self.ed_period = self._settings_dialog.ed_period
        self.ed_data_dir_adv = self._settings_dialog.ed_data_dir_adv
        self.btn_pick_data_adv = self._settings_dialog.btn_pick_data_adv
        self.ed_report_dir = self._settings_dialog.ed_report_dir
        self.ed_desktop_exe = self._settings_dialog.ed_desktop_exe
        self.ed_web_url = self._settings_dialog.ed_web_url
        self.ed_reason = self._settings_dialog.ed_reason
        self.sp_retries = self._settings_dialog.sp_retries
        self.sp_timeout = self._settings_dialog.sp_timeout
        self.sp_stability = self._settings_dialog.sp_stability
        self.sp_cdp = self._settings_dialog.sp_cdp
        self.chk_chrome = self._settings_dialog.chk_chrome
        self.chk_headless = self._settings_dialog.chk_headless
        self.ed_admin_user = self._settings_dialog.ed_admin_user
        self.ed_admin_pass = self._settings_dialog.ed_admin_pass
        self.btn_toggle_admin_pass = self._settings_dialog.btn_toggle_admin_pass
        self.chk_acc_retry = self._settings_dialog.chk_acc_retry
        self.chk_acc_dryrun = self._settings_dialog.chk_acc_dryrun
        self.chk_must_change_reset = self._settings_dialog.chk_must_change_reset

        self._apply_pastel_sidebar_theme()
        self._build_ui()
        self._load_config_into_ui()

        shortcut = QShortcut(QKeySequence("Ctrl+Shift+Q"), self)
        shortcut.activated.connect(self._on_emergency_stop)

    def _load_app_icon(self) -> None:
        for fname in ("vtvl_logo.png", "vtvl_logo.ico"):
            p = get_asset_path(fname)
            if p.exists():
                icon = QIcon(str(p))
                if not icon.isNull():
                    self.setWindowIcon(icon)
                    app = QApplication.instance()
                    if app is not None:
                        app.setWindowIcon(icon)
                    return

    def _apply_pastel_sidebar_theme(self) -> None:
        self.setStyleSheet(
            """
            QMainWindow {
                background-color: #FFF9FB;
            }
            QWidget {
                font-family: 'Segoe UI', 'Arial', sans-serif;
                font-size: 9.5pt;
                color: #2D1E27;
            }
            QFrame#sidebarFrame {
                background-color: #FFF0F6;
                border-right: 1px solid #F3D1DF;
            }
            QLabel#sidebarSection {
                color: #9C5A76;
                font-size: 7.8pt;
                font-weight: bold;
                padding: 6px 8px 2px 8px;
                letter-spacing: 0.6px;
            }
            QPushButton[navItem="true"] {
                text-align: left;
                padding: 9px 12px;
                border-radius: 8px;
                border: 1px solid transparent;
                background-color: transparent;
                color: #5C223B;
                font-weight: 600;
                font-size: 9.5pt;
            }
            QPushButton[navItem="true"]:hover:!checked {
                background-color: #FDE4EE;
                color: #7A1641;
            }
            QPushButton[navItem="true"]:checked {
                background-color: #FAD8E7;
                color: #7A1641;
                border: 1px solid #F0A3C2;
                border-left: 4px solid #DB6B9A;
                font-weight: bold;
            }
            QPushButton[utilItem="true"] {
                text-align: left;
                padding: 7px 12px;
                border-radius: 7px;
                border: 1px solid transparent;
                background-color: transparent;
                color: #6B2948;
                font-weight: 600;
                font-size: 9pt;
            }
            QPushButton[utilItem="true"]:hover {
                background-color: #FCE3EE;
                border-color: #F3C2D6;
                color: #7A1641;
            }
            QPushButton[utilItem="true"]:disabled {
                color: #B899A6;
            }
            QFrame#headerCard, QFrame#controlCard, QFrame#tableCard, QFrame#logCard {
                background-color: #FFFFFF;
                border: 1px solid #F3D1DF;
                border-radius: 10px;
            }
            QFrame#tierPill, QFrame#srcPill {
                background-color: #FFF4F8;
                border: 1px solid #F3D1DF;
                border-radius: 8px;
            }
            QLineEdit, QSpinBox, QComboBox {
                background-color: #FFFFFF;
                border: 1px solid #E9CAD8;
                border-radius: 6px;
                padding: 4px 8px;
                min-height: 22px;
                color: #2D1E27;
            }
            QLineEdit:focus, QSpinBox:focus, QComboBox:focus {
                border: 1.5px solid #E685AE;
            }
            QLineEdit:disabled, QSpinBox:disabled, QComboBox:disabled {
                background-color: #FAF5F7;
                color: #A08B95;
            }
            QPushButton {
                background-color: #FFF4F8;
                border: 1px solid #F1C4D7;
                border-radius: 6px;
                padding: 5px 11px;
                color: #6B1E40;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #FCE3EE;
                border-color: #E896B8;
            }
            QPushButton:pressed {
                background-color: #FAD3E4;
            }
            QPushButton:disabled {
                background-color: #FAF5F7;
                color: #B59EA8;
                border-color: #EFE0E6;
            }
            QPushButton[btnRole="step1"] {
                background-color: #FCE9F1;
                border: 1.5px solid #ED9DC0;
                color: #7A1641;
                font-weight: bold;
                padding: 0 13px;
            }
            QPushButton[btnRole="step1"]:hover {
                background-color: #FAD7E6;
            }
            QPushButton[btnRole="primary"] {
                background-color: #F6BED6;
                border: 1.5px solid #E37EA8;
                color: #691036;
                font-weight: bold;
                padding: 0 15px;
            }
            QPushButton[btnRole="primary"]:hover {
                background-color: #F2AAC9;
            }
            QPushButton[btnRole="danger"] {
                background-color: #FDE2E7;
                border: 1.5px solid #F292A5;
                color: #9F1239;
                font-weight: bold;
                padding: 0 13px;
            }
            QPushButton[btnRole="danger"]:hover {
                background-color: #FBC8D2;
            }
            QPushButton[btnRole="danger"]:disabled {
                background-color: #FAF5F7;
                color: #C2A9B2;
                border-color: #EFE0E6;
            }
            QPushButton[segBtn="true"] {
                padding: 4px 12px;
                border-radius: 6px;
                border: 1px solid transparent;
                background-color: transparent;
                color: #6B3C52;
                font-weight: 600;
            }
            QPushButton[segBtn="true"]:checked {
                background-color: #FAD8E7;
                border-color: #ED9DC0;
                color: #7A1641;
                font-weight: bold;
            }
            QPushButton[segBtn="true"]:hover:!checked {
                background-color: #FDEAF2;
            }
            QCheckBox {
                spacing: 6px;
                color: #3B2330;
            }
            QProgressBar {
                border: 1px solid #F1C4D7;
                border-radius: 7px;
                background-color: #FFF4F8;
                text-align: center;
                font-weight: bold;
                color: #7A1641;
                min-height: 18px;
                max-height: 18px;
            }
            QProgressBar::chunk {
                background-color: #F5B5D0;
                border-radius: 6px;
            }
            QTableWidget {
                background-color: #FFFFFF;
                alternate-background-color: #FFFBFD;
                border: none;
                gridline-color: #F5E6ED;
                selection-background-color: #FDE6F0;
                selection-color: #2D1E27;
            }
            QTableWidget::item {
                padding: 4px 6px;
            }
            QHeaderView::section {
                background-color: #FFF3F8;
                color: #6B1E40;
                font-weight: bold;
                padding: 6px 6px;
                border: none;
                border-right: 1px solid #F3D1DF;
                border-bottom: 1px solid #F0C4D7;
            }
            QPlainTextEdit#liveLogBox {
                background-color: #FFFDFE;
                color: #3B2A33;
                border: none;
                border-bottom-left-radius: 9px;
                border-bottom-right-radius: 9px;
                padding: 6px 9px;
            }
            QSplitter::handle {
                background-color: #F3D1DF;
                height: 4px;
                border-radius: 2px;
            }
            """
        )

    def _is_work_active(self) -> bool:
        if self._is_busy or self._updating_now:
            return True
        if self._worker_thread is not None and self._worker_thread.is_alive():
            return True
        if self._engine is not None and self._engine.is_running:
            return True
        if self._account_engine is not None and self._account_engine.is_running:
            return True
        return False

    def lbl_stats_set_safe(self, text: str) -> None:
        self.lbl_stats.setText(text)

    @staticmethod
    def _hbox(*widgets) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(5)
        for item in widgets:
            lay.addWidget(item)
        return w

    # ------------------------------------------------------------------
    # UI Construction — Left Sidebar + Slim Top Header + Clean Content Area
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        outer = QHBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # ==================== LEFT SIDEBAR ====================
        sidebar = QFrame()
        sidebar.setObjectName("sidebarFrame")
        sidebar.setFixedWidth(206)
        sb_lay = QVBoxLayout(sidebar)
        sb_lay.setContentsMargins(10, 12, 10, 10)
        sb_lay.setSpacing(4)

        # Brand header
        brand_row = QHBoxLayout()
        brand_row.setSpacing(8)
        self.lbl_logo = QLabel()
        self.lbl_logo.setFixedSize(40, 40)
        self.lbl_logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo_path = get_asset_path("vtvl_logo.png")
        if logo_path.exists():
            pm = QPixmap(str(logo_path))
            if not pm.isNull():
                self.lbl_logo.setPixmap(
                    pm.scaled(40, 40, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                )
        brand_row.addWidget(self.lbl_logo)

        b_txt = QVBoxLayout()
        b_txt.setContentsMargins(0, 0, 0, 0)
        b_txt.setSpacing(2)
        lbl_brand = QLabel("VTVL Auto")
        lbl_brand.setStyleSheet("font-size: 11.5pt; font-weight: bold; color: #6E133A;")
        lbl_ver = QLabel(f"v{APP_VERSION}")
        lbl_ver.setFixedWidth(54)
        lbl_ver.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl_ver.setStyleSheet(
            "background-color: #FAD8E7; color: #7A1641; font-size: 7.8pt; font-weight: bold; "
            "padding: 1px 6px; border-radius: 8px;"
        )
        b_txt.addWidget(lbl_brand)
        b_txt.addWidget(lbl_ver)
        brand_row.addLayout(b_txt, 1)
        sb_lay.addLayout(brand_row)

        sep_top = QFrame()
        sep_top.setFrameShape(QFrame.Shape.HLine)
        sep_top.setStyleSheet("color: #F3D1DF; margin: 6px 0 4px 0;")
        sb_lay.addWidget(sep_top)

        # Section: QUY TRÌNH
        lbl_sec1 = QLabel("QUY TRÌNH")
        lbl_sec1.setObjectName("sidebarSection")
        sb_lay.addWidget(lbl_sec1)

        self.nav_btn_group = QButtonGroup(self)
        self.nav_btn_group.setExclusive(True)
        self._mode_buttons: Dict[AppMode, QPushButton] = {}

        def _make_nav_btn(label: str, tip: str, on_click) -> QPushButton:
            btn = QPushButton(label)
            btn.setCheckable(True)
            btn.setProperty("navItem", "true")
            btn.setToolTip(tip)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(on_click)
            self.nav_btn_group.addButton(btn)
            sb_lay.addWidget(btn)
            return btn

        self.btn_nav_raw = _make_nav_btn(
            "📦 0. Chuẩn hóa thô",
            "Bóc tách 1 hoặc nhiều file ZIP / thư mục thô không chuẩn → lọc 10 biểu VTVL → xuất bộ chuẩn & nạp thẳng vào tool (offline 100%).",
            lambda _c: self._select_nav_page("RAW"),
        )
        self.btn_nav_m1 = _make_nav_btn(
            "🔑 1. Đổi TK/MK",
            "Lấy mật khẩu tạm, đổi MK Bí thư (Web) & Nhập liệu (App), tự dò TK, chạy lại từng dòng chọn.",
            lambda _c: self._set_mode(AppMode.ACCOUNT_SETUP),
        )
        self.btn_nav_m2 = _make_nav_btn(
            "📋 2. Nhập liệu",
            "Chạy quy trình trả hồ sơ → xóa cũ → nhập Excel → giao nộp → phê duyệt → đóng gói (có + Thêm thủ công & Tối ưu tốc độ).",
            lambda _c: self._set_mode(AppMode.DATA_ENTRY),
        )
        self.btn_nav_m3 = _make_nav_btn(
            "🚀 3. Toàn trình",
            "Chạy khép kín từ A–Z: Lấy/Đổi MK → Đối soát & ghép file → Chạy Nhập liệu toàn bộ danh sách.",
            lambda _c: self._set_mode(AppMode.FULL_PIPELINE),
        )
        self._mode_buttons[AppMode.ACCOUNT_SETUP] = self.btn_nav_m1
        self._mode_buttons[AppMode.DATA_ENTRY] = self.btn_nav_m2
        self._mode_buttons[AppMode.FULL_PIPELINE] = self.btn_nav_m3

        sb_lay.addSpacing(8)
        sep_mid = QFrame()
        sep_mid.setFrameShape(QFrame.Shape.HLine)
        sep_mid.setStyleSheet("color: #F3D1DF; margin: 4px 0;")
        sb_lay.addWidget(sep_mid)

        # Section: TIỆN ÍCH
        lbl_sec2 = QLabel("TIỆN ÍCH")
        lbl_sec2.setObjectName("sidebarSection")
        sb_lay.addWidget(lbl_sec2)

        def _make_util_btn(label: str, tip: str, on_click) -> QPushButton:
            btn = QPushButton(label)
            btn.setProperty("utilItem", "true")
            btn.setToolTip(tip)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(on_click)
            sb_lay.addWidget(btn)
            return btn

        self.btn_open_report = _make_util_btn(
            "📂 Mở BAO_CAO",
            "Mở thư mục báo cáo ket_qua.xlsx, nhật ký chạy và ảnh chụp lỗi",
            self._on_open_report_dir,
        )
        self.btn_health = _make_util_btn(
            "⚡ KT Web / App",
            "Kiểm tra nhanh kết nối cổng Web và Desktop App Kê khai VTVL",
            self._on_health_check,
        )
        self.btn_settings = _make_util_btn(
            "⚙ Cài đặt",
            "Mở bảng Cài đặt: Kỳ kê khai, Thư mục BAO_CAO/DU_LIEU_GHEP, TK Quản trị, Timeout, CDP, Dry-run...",
            self._on_open_settings,
        )
        self.btn_update = _make_util_btn(
            "↻ Cập nhật",
            "Kiểm tra & cập nhật bản mới từ GitHub (hỗ trợ chuẩn SSL Windows, tự đóng & mở lại bản mới, giữ nguyên dữ liệu).",
            self._on_check_update,
        )

        sb_lay.addStretch()

        lbl_hotkey = QLabel("Phím tắt dừng:\nCtrl + Shift + Q")
        lbl_hotkey.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl_hotkey.setStyleSheet(
            "color: #9C5A76; font-size: 8pt; background-color: #FCEAF2; "
            "border: 1px solid #F3D1DF; border-radius: 7px; padding: 6px;"
        )
        sb_lay.addWidget(lbl_hotkey)

        outer.addWidget(sidebar)

        # ==================== MAIN RIGHT COLUMN ====================
        right_col = QWidget()
        right_lay = QVBoxLayout(right_col)
        right_lay.setContentsMargins(12, 10, 12, 10)
        right_lay.setSpacing(8)

        # ---- Top Slim Header Card ----
        header_card = QFrame()
        header_card.setObjectName("headerCard")
        hdr_lay = QHBoxLayout(header_card)
        hdr_lay.setContentsMargins(14, 8, 12, 8)
        hdr_lay.setSpacing(10)

        title_col = QVBoxLayout()
        title_col.setContentsMargins(0, 0, 0, 0)
        title_col.setSpacing(1)
        self.lbl_page_title = QLabel("2. Nhập liệu hồ sơ VTVL")
        self.lbl_page_title.setStyleSheet("font-size: 12pt; font-weight: bold; color: #6E133A;")
        self.lbl_page_subtitle = QLabel("")
        self.lbl_page_subtitle.setStyleSheet("font-size: 8.5pt; color: #7C5366;")
        title_col.addWidget(self.lbl_page_title)
        title_col.addWidget(self.lbl_page_subtitle)
        hdr_lay.addLayout(title_col, 1)

        # 2 cấp / 3 cấp segmented pill
        tier_pill = QFrame()
        tier_pill.setObjectName("tierPill")
        tier_lay = QHBoxLayout(tier_pill)
        tier_lay.setContentsMargins(6, 3, 4, 3)
        tier_lay.setSpacing(3)
        lbl_tier = QLabel("Cấp duyệt:")
        lbl_tier.setStyleSheet("font-weight: bold; color: #6B2948; font-size: 8.5pt;")
        tier_lay.addWidget(lbl_tier)

        self.tier_btn_group = QButtonGroup(self)
        self.tier_btn_group.setExclusive(True)
        self.btn_tier_2 = QPushButton("2 cấp (1 Bí thư)")
        self.btn_tier_2.setCheckable(True)
        self.btn_tier_2.setMinimumWidth(122)
        self.btn_tier_2.setProperty("segBtn", "true")
        self.btn_tier_2.setToolTip("2 cấp (mặc định): 1 TK Bí thư + 1 TK Nhập liệu (thong_tin.txt 3 dòng)")
        self.btn_tier_2.clicked.connect(lambda _c: self._set_hierarchy_levels(2))

        self.btn_tier_3 = QPushButton("3 cấp (2 Bí thư)")
        self.btn_tier_3.setCheckable(True)
        self.btn_tier_3.setMinimumWidth(122)
        self.btn_tier_3.setProperty("segBtn", "true")
        self.btn_tier_3.setToolTip("3 cấp: 2 TK Bí thư (Cấp trên trả + Cấp dưới trả/duyệt/đóng gói) + 1 TK Nhập liệu (4 dòng)")
        self.btn_tier_3.clicked.connect(lambda _c: self._set_hierarchy_levels(3))

        self.tier_btn_group.addButton(self.btn_tier_2)
        self.tier_btn_group.addButton(self.btn_tier_3)
        tier_lay.addWidget(self.btn_tier_2)
        tier_lay.addWidget(self.btn_tier_3)
        hdr_lay.addWidget(tier_pill)

        # Pinned Emergency Stop button (always top-right!)
        self.btn_stop = QPushButton("■ DỪNG KHẨN CẤP")
        self.btn_stop.setProperty("btnRole", "danger")
        self.btn_stop.setMinimumHeight(34)
        self.btn_stop.setEnabled(False)
        self.btn_stop.setToolTip("Dừng khẩn cấp ngay sau thao tác hiện tại (Ctrl+Shift+Q)")
        self.btn_stop.clicked.connect(self._on_emergency_stop)
        hdr_lay.addWidget(self.btn_stop)

        right_lay.addWidget(header_card)

        # ---- Main Content Stack: Index 0 = Page 0 (Chuẩn hóa thô), Index 1 = Modes 1/2/3 Workspace ----
        self.main_stack = QStackedWidget()
        self.page_raw = self._build_raw_normalizer_page()
        self.page_workspace = self._build_workspace_page()
        self.main_stack.addWidget(self.page_raw)        # index 0
        self.main_stack.addWidget(self.page_workspace)  # index 1
        right_lay.addWidget(self.main_stack, 1)

        outer.addWidget(right_col, 1)

    # ------------------------------------------------------------------
    # Page 0: 📦 Chuẩn hóa dữ liệu thô (100% Offline, Deterministic)
    # ------------------------------------------------------------------
    def _build_raw_normalizer_page(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)

        # Top control card (2 clean rows)
        ctrl = QFrame()
        ctrl.setObjectName("controlCard")
        c_lay = QVBoxLayout(ctrl)
        c_lay.setContentsMargins(12, 9, 12, 9)
        c_lay.setSpacing(7)

        r1 = QHBoxLayout()
        r1.setSpacing(6)
        self.btn_raw_add_zip = QPushButton("+ Chọn file ZIP")
        self.btn_raw_add_zip.setMinimumHeight(32)
        self.btn_raw_add_zip.setToolTip("Chọn 1 hoặc nhiều file nén .zip (hỗ trợ cả ZIP lồng ZIP & đường dẫn dài >260 ký tự)")
        self.btn_raw_add_zip.clicked.connect(self._on_raw_add_zips)

        self.btn_raw_add_dir = QPushButton("+ Chọn thư mục")
        self.btn_raw_add_dir.setMinimumHeight(32)
        self.btn_raw_add_dir.setToolTip("Chọn thư mục thô bất kỳ (kể cả chứa file .docx, .pdf, file phụ lộn xộn)")
        self.btn_raw_add_dir.clicked.connect(self._on_raw_add_dir)

        self.btn_raw_clear = QPushButton("✕ Xóa nguồn")
        self.btn_raw_clear.setMinimumHeight(32)
        self.btn_raw_clear.clicked.connect(self._on_raw_clear_sources)

        self.lbl_raw_sources = QLabel("Chưa chọn nguồn — bấm '+ Chọn file ZIP' hoặc '+ Chọn thư mục' để bắt đầu.")
        self.lbl_raw_sources.setStyleSheet(
            "color: #6B3C52; background-color: #FFF5F9; border: 1px dashed #EBBCD0; "
            "border-radius: 6px; padding: 5px 10px;"
        )
        r1.addWidget(self.btn_raw_add_zip)
        r1.addWidget(self.btn_raw_add_dir)
        r1.addWidget(self.btn_raw_clear)
        r1.addWidget(self.lbl_raw_sources, 1)
        c_lay.addLayout(r1)

        r2 = QHBoxLayout()
        r2.setSpacing(8)
        r2.addWidget(QLabel("MK mới (cột J, tùy chọn):"))
        self.ed_raw_new_pwd = QLineEdit()
        self.ed_raw_new_pwd.setPlaceholderText("VD: MatKhauMoi@2026 (để trống nếu chưa đổi)")
        self.ed_raw_new_pwd.setMaximumWidth(210)
        r2.addWidget(self.ed_raw_new_pwd)

        r2.addWidget(QLabel("Mẫu Excel xuất:"))
        self.cmb_raw_tpl_mode = QComboBox()
        self.cmb_raw_tpl_mode.addItems([
            "Chế độ 1 & 3 (Lấy/Đổi MK & Toàn trình)",
            "Chế độ 2 (Nhập liệu trực tiếp)",
        ])
        self.cmb_raw_tpl_mode.setMinimumWidth(240)
        r2.addWidget(self.cmb_raw_tpl_mode)

        r2.addStretch()

        self.btn_raw_scan = QPushButton("① Quét && Kiểm tra")
        self.btn_raw_scan.setProperty("btnRole", "step1")
        self.btn_raw_scan.setMinimumHeight(34)
        self.btn_raw_scan.clicked.connect(self._on_raw_scan)

        self.btn_raw_export = QPushButton("② Xuất bộ chuẩn && Nạp vào Tool")
        self.btn_raw_export.setProperty("btnRole", "primary")
        self.btn_raw_export.setMinimumHeight(34)
        self.btn_raw_export.setEnabled(False)
        self.btn_raw_export.clicked.connect(self._on_raw_export)

        r2.addWidget(self.btn_raw_scan)
        r2.addWidget(self.btn_raw_export)
        c_lay.addLayout(r2)
        lay.addWidget(ctrl)

        # Preview Card
        tcard = QFrame()
        tcard.setObjectName("tableCard")
        tc_lay = QVBoxLayout(tcard)
        tc_lay.setContentsMargins(0, 0, 0, 0)
        tc_lay.setSpacing(0)

        bar = QFrame()
        bar.setStyleSheet(
            "QFrame { background-color: #FFF7FA; border-bottom: 1px solid #F3D1DF; "
            "border-top-left-radius: 9px; border-top-right-radius: 9px; }"
        )
        b_lay = QHBoxLayout(bar)
        b_lay.setContentsMargins(10, 6, 10, 6)
        b_lay.setSpacing(6)

        self._raw_flt_group = QButtonGroup(self)
        self._raw_flt_group.setExclusive(True)

        def _flt_btn(lbl: str, mode: str) -> QPushButton:
            b = QPushButton(lbl)
            b.setCheckable(True)
            b.setProperty("segBtn", "true")
            b.clicked.connect(lambda _c, m=mode: self._set_raw_filter(m))
            self._raw_flt_group.addButton(b)
            b_lay.addWidget(b)
            return b

        self.btn_raw_flt_all = _flt_btn("Tất cả (0)", "ALL")
        self.btn_raw_flt_ok = _flt_btn("Hợp lệ && Cảnh báo (0)", "OK_WARN")
        self.btn_raw_flt_err = _flt_btn("Trùng && Lỗi (0)", "CONFLICT_ERR")
        self.btn_raw_flt_ign = _flt_btn("File phụ đã loại (0)", "IGNORED")
        self.btn_raw_flt_all.setChecked(True)

        b_lay.addStretch()

        self.lbl_raw_kpi = QLabel("Sẵn sàng quét dữ liệu thô (nhấp đúp ô Mã / Xã / Đơn vị để sửa trực tiếp).")
        self.lbl_raw_kpi.setStyleSheet("color: #6B2948; font-size: 8.5pt; font-weight: 600;")
        b_lay.addWidget(self.lbl_raw_kpi)

        self.ed_raw_search = QLineEdit()
        self.ed_raw_search.setPlaceholderText("🔍 Tìm mã, xã, tên file...")
        self.ed_raw_search.setClearButtonEnabled(True)
        self.ed_raw_search.setFixedWidth(200)
        self.ed_raw_search.textChanged.connect(self._render_raw_tables)
        b_lay.addWidget(self.ed_raw_search)
        tc_lay.addWidget(bar)

        self.raw_table_stack = QStackedWidget()

        # Table 0: Editable candidates table
        self.raw_table = QTableWidget(0, 10)
        self.raw_table.setHorizontalHeaderLabels([
            "Chọn",
            "Trạng thái",
            "Mã hồ sơ ✎",
            "Xã, phường ✎",
            "Đơn vị ✎",
            "File gốc (.xlsx)",
            "Kỳ kê khai",
            "A1 / D2",
            "SHA-256",
            "Nguồn & Ghi chú",
        ])
        for i, w in enumerate((52, 128, 145, 138, 220, 195, 118, 72, 74)):
            self.raw_table.setColumnWidth(i, w)
        self.raw_table.setAlternatingRowColors(True)
        self.raw_table.verticalHeader().setVisible(False)
        self.raw_table.verticalHeader().setDefaultSectionSize(30)
        self.raw_table.horizontalHeader().setStretchLastSection(True)
        self.raw_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.raw_table.itemChanged.connect(self._on_raw_item_changed)
        self.raw_table_stack.addWidget(self.raw_table)

        # Table 1: Ignored auxiliary files table
        self.raw_ignored_table = QTableWidget(0, 5)
        self.raw_ignored_table.setHorizontalHeaderLabels([
            "STT", "Tên file", "Lý do loại tự động", "Kích thước", "Đường dẫn nguồn",
        ])
        for i, w in enumerate((48, 260, 290, 95)):
            self.raw_ignored_table.setColumnWidth(i, w)
        self.raw_ignored_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.raw_ignored_table.setAlternatingRowColors(True)
        self.raw_ignored_table.verticalHeader().setVisible(False)
        self.raw_ignored_table.verticalHeader().setDefaultSectionSize(28)
        self.raw_ignored_table.horizontalHeader().setStretchLastSection(True)
        self.raw_table_stack.addWidget(self.raw_ignored_table)

        tc_lay.addWidget(self.raw_table_stack, 1)
        lay.addWidget(tcard, 1)
        return page

    # ------------------------------------------------------------------
    # Pages 1, 2, 3: Unified Clean Workspace (Compact Control Card + Table + Collapsible Log)
    # ------------------------------------------------------------------
    def _build_workspace_page(self) -> QWidget:
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)

        # ---- Compact Per-Mode Control Card (max 2 rows!) ----
        ctrl_card = QFrame()
        ctrl_card.setObjectName("controlCard")
        cc_lay = QVBoxLayout(ctrl_card)
        cc_lay.setContentsMargins(12, 9, 12, 9)
        cc_lay.setSpacing(0)

        self.ctrl_stack = QStackedWidget()

        # Shared synchronized LineEdits across Mode 1 / Mode 2(Excel) / Mode 3
        self.ed_acc_excel = QLineEdit()
        self.ed_acc_excel.setPlaceholderText("Chọn file Excel danh sách tài khoản (.xlsx)...")
        self.ed_acc_excel_m2 = QLineEdit()
        self.ed_acc_excel_m2.setPlaceholderText("File Excel TK/MK đã có mật khẩu (.xlsx)...")
        self.ed_acc_excel_m3 = QLineEdit()
        self.ed_acc_excel_m3.setPlaceholderText("File Excel danh sách tài khoản (.xlsx)...")
        _sync_line_edits([self.ed_acc_excel, self.ed_acc_excel_m2, self.ed_acc_excel_m3])

        self.ed_excel_src_dir = QLineEdit()
        self.ed_excel_src_dir.setPlaceholderText("Thư mục chứa các file .xlsx kê khai...")
        self.ed_excel_src_m2 = QLineEdit()
        self.ed_excel_src_m2.setPlaceholderText("Thư mục chứa các file .xlsx kê khai...")
        _sync_line_edits([self.ed_excel_src_dir, self.ed_excel_src_m2])

        self.ed_filter_ward = QLineEdit()
        self.ed_filter_ward.setPlaceholderText("Lọc xã (trống=tất cả)")
        self.ed_filter_ward.setMaximumWidth(165)
        self.ed_filter_ward_m3 = QLineEdit()
        self.ed_filter_ward_m3.setPlaceholderText("Lọc xã (trống=tất cả)")
        self.ed_filter_ward_m3.setMaximumWidth(155)
        _sync_line_edits([self.ed_filter_ward, self.ed_filter_ward_m3])

        self.ed_upper_secretary = QLineEdit()
        self.ed_upper_secretary.setPlaceholderText("3 cấp — TK | MK Bí thư Cấp trên (Tỉnh), VD: pheduyet_tinh | MatKhauTinh123")
        self.ed_upper_sec_m2 = QLineEdit()
        self.ed_upper_sec_m2.setPlaceholderText("3 cấp — TK | MK Bí thư Cấp trên (Tỉnh), VD: pheduyet_tinh | MatKhauTinh123")
        _sync_line_edits([self.ed_upper_secretary, self.ed_upper_sec_m2])

        self.chk_pipeline_parallel = QCheckBox("⚡ Tối ưu tốc độ")
        self.chk_pipeline_parallel.setStyleSheet("QCheckBox { font-weight: bold; color: #7A1641; }")
        self.chk_pipeline_parallel.setToolTip(
            "Dây chuyền 3 làn song song: Chrome A trả trước 1 ĐV (N+1) || App Desktop nhập liệu liên tục || Chrome B duyệt & đóng gói."
        )
        self.chk_pipeline_parallel_m3 = QCheckBox("⚡ Tối ưu tốc độ")
        self.chk_pipeline_parallel_m3.setStyleSheet("QCheckBox { font-weight: bold; color: #7A1641; }")
        self.chk_pipeline_parallel_m3.setToolTip(self.chk_pipeline_parallel.toolTip())
        _sync_checkboxes([self.chk_pipeline_parallel, self.chk_pipeline_parallel_m3])

        self.chk_continue_on_error = QCheckBox("Lỗi → chuyển ĐV khác")
        self.chk_continue_on_error.setToolTip("Khi 1 đơn vị gặp lỗi, ghi báo cáo và tự động chuyển sang đơn vị tiếp theo.")
        self.chk_continue_on_error_m3 = QCheckBox("Lỗi → chuyển ĐV khác")
        self.chk_continue_on_error_m3.setToolTip(self.chk_continue_on_error.toolTip())
        _sync_checkboxes([self.chk_continue_on_error, self.chk_continue_on_error_m3])

        # -------- PANEL 0: MODE 1 (Lấy & Đổi TK/MK) --------
        p_m1 = QWidget()
        m1_v = QVBoxLayout(p_m1)
        m1_v.setContentsMargins(0, 0, 0, 0)
        m1_v.setSpacing(7)

        m1_r1 = QHBoxLayout()
        m1_r1.setSpacing(6)
        m1_r1.addWidget(QLabel("Excel TK:"))
        m1_r1.addWidget(self.ed_acc_excel, 1)
        self.btn_pick_acc = QPushButton("Chọn...")
        self.btn_pick_acc.clicked.connect(self._pick_account_excel)
        self.btn_create_tpl = QPushButton("+ Tạo mẫu")
        self.btn_create_tpl.clicked.connect(self._on_create_template_xlsx)
        btn_open_acc = QPushButton("Mở")
        btn_open_acc.clicked.connect(self._on_open_account_excel)
        m1_r1.addWidget(self.btn_pick_acc)
        m1_r1.addWidget(self.btn_create_tpl)
        m1_r1.addWidget(btn_open_acc)
        m1_r1.addSpacing(8)
        m1_r1.addWidget(QLabel("Lọc xã:"))
        m1_r1.addWidget(self.ed_filter_ward)
        self.lbl_m1_flags = QLabel("")
        self.lbl_m1_flags.setFixedHeight(26)
        self.lbl_m1_flags.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_m1_flags.setStyleSheet(
            "color: #831843; background-color: #FCE8F1; border: 1px solid #F3C2D6; "
            "border-radius: 6px; padding: 2px 9px; font-size: 8.2pt; font-weight: 600;"
        )
        self.lbl_m1_flags.setVisible(False)
        m1_r1.addWidget(self.lbl_m1_flags)
        m1_v.addLayout(m1_r1)

        m1_r2 = QHBoxLayout()
        m1_r2.setSpacing(6)
        self.btn_m1_reload = QPushButton("① Xem trước Excel")
        self.btn_m1_reload.setProperty("btnRole", "step1")
        self.btn_m1_reload.setMinimumHeight(34)
        self.btn_m1_reload.clicked.connect(self._on_preview_account_excel)

        self.btn_m1_run = QPushButton("▶ ② Bắt đầu Lấy && Đổi TK/MK")
        self.btn_m1_run.setProperty("btnRole", "primary")
        self.btn_m1_run.setMinimumHeight(34)
        self.btn_m1_run.clicked.connect(self._on_run_mode1_account_setup)

        self.btn_m1_run_sel = QPushButton("▷ Chạy dòng chọn")
        self.btn_m1_run_sel.setMinimumHeight(34)
        self.btn_m1_run_sel.setEnabled(False)
        self.btn_m1_run_sel.setToolTip(
            "Chạy lại riêng các dòng đang chọn trên bảng — HỖ TRỢ CẢ DÒNG ĐÃ SUCCESS (chọn phạm vi Bí thư / Nhập liệu / Toàn bộ)."
        )
        self.btn_m1_run_sel.clicked.connect(self._on_mode1_run_selected)

        self.btn_m1_remove_sel = QPushButton("✕ Bỏ dòng chọn")
        self.btn_m1_remove_sel.setMinimumHeight(34)
        self.btn_m1_remove_sel.setEnabled(False)
        self.btn_m1_remove_sel.setToolTip("Bỏ tạm các dòng đang chọn khỏi lượt chạy này (KHÔNG xóa dòng trong file Excel gốc).")
        self.btn_m1_remove_sel.clicked.connect(self._on_mode1_remove_selected)

        sep_m1 = QFrame()
        sep_m1.setFrameShape(QFrame.Shape.VLine)
        sep_m1.setStyleSheet("color: #F3D1DF;")

        self.btn_m1_resolve = QPushButton("Tự dò TK (F/K)")
        self.btn_m1_resolve.setMinimumHeight(34)
        self.btn_m1_resolve.clicked.connect(self._on_run_resolve_accounts)

        self.btn_m1_org = QPushButton("Lấy Mã cơ quan")
        self.btn_m1_org.setMinimumHeight(34)
        self.btn_m1_org.clicked.connect(self._on_run_fetch_org_codes)

        for w in (
            self.btn_m1_reload,
            self.btn_m1_run,
            self.btn_m1_run_sel,
            self.btn_m1_remove_sel,
            sep_m1,
            self.btn_m1_resolve,
            self.btn_m1_org,
        ):
            m1_r2.addWidget(w)
        m1_r2.addStretch()
        m1_v.addLayout(m1_r2)
        self.ctrl_stack.addWidget(p_m1)  # index 0

        # -------- PANEL 1: MODE 2 (Nhập liệu) --------
        p_m2 = QWidget()
        m2_v = QVBoxLayout(p_m2)
        m2_v.setContentsMargins(0, 0, 0, 0)
        m2_v.setSpacing(7)

        m2_r1 = QHBoxLayout()
        m2_r1.setSpacing(8)

        src_pill = QFrame()
        src_pill.setObjectName("srcPill")
        sp_lay = QHBoxLayout(src_pill)
        sp_lay.setContentsMargins(3, 2, 3, 2)
        sp_lay.setSpacing(2)
        self.src_btn_group = QButtonGroup(self)
        self.src_btn_group.setExclusive(True)
        self.btn_src_folder = QPushButton("📁 DU_LIEU")
        self.btn_src_folder.setCheckable(True)
        self.btn_src_folder.setProperty("segBtn", "true")
        self.btn_src_folder.setToolTip("Đọc trực tiếp các thư mục con chuẩn (thong_tin.txt + 1 .xlsx) trong DU_LIEU")
        self.btn_src_folder.clicked.connect(lambda _c: self._set_data_entry_source("FOLDER"))

        self.btn_src_excel = QPushButton("📊 Excel TK/MK")
        self.btn_src_excel.setCheckable(True)
        self.btn_src_excel.setProperty("segBtn", "true")
        self.btn_src_excel.setToolTip("Ghép File Excel TK/MK + Thư mục file kê khai vào hàng đợi (không chạy đổi MK)")
        self.btn_src_excel.clicked.connect(lambda _c: self._set_data_entry_source("EXCEL"))

        self.src_btn_group.addButton(self.btn_src_folder)
        self.src_btn_group.addButton(self.btn_src_excel)
        sp_lay.addWidget(self.btn_src_folder)
        sp_lay.addWidget(self.btn_src_excel)
        m2_r1.addWidget(src_pill)

        # Sub-bar A: Folder picker (when FOLDER selected)
        self.m2_folder_inputs = QWidget()
        f_lay = QHBoxLayout(self.m2_folder_inputs)
        f_lay.setContentsMargins(0, 0, 0, 0)
        f_lay.setSpacing(5)
        f_lay.addWidget(QLabel("Thư mục:"))
        self.ed_data_dir = QLineEdit()
        self.ed_data_dir.setPlaceholderText("Chọn thư mục DU_LIEU chứa các thư mục con đơn vị...")
        self.btn_pick_data = QPushButton("Chọn...")
        self.btn_pick_data.clicked.connect(lambda: self._pick_dir(self.ed_data_dir, "Chọn thư mục DU_LIEU"))
        btn_open_data = QPushButton("Mở")
        btn_open_data.clicked.connect(self._on_open_data_dir)
        f_lay.addWidget(self.ed_data_dir, 1)
        f_lay.addWidget(self.btn_pick_data)
        f_lay.addWidget(btn_open_data)
        m2_r1.addWidget(self.m2_folder_inputs, 1)

        # Sub-bar B: Excel + declaration folder pickers (when EXCEL selected)
        self.m2_excel_inputs = QWidget()
        e_lay = QHBoxLayout(self.m2_excel_inputs)
        e_lay.setContentsMargins(0, 0, 0, 0)
        e_lay.setSpacing(5)
        e_lay.addWidget(QLabel("Excel TK:"))
        e_lay.addWidget(self.ed_acc_excel_m2, 1)
        self.btn_pick_acc_m2 = QPushButton("Chọn...")
        self.btn_pick_acc_m2.clicked.connect(self._pick_account_excel)
        self.btn_create_tpl_m2 = QPushButton("+ Mẫu")
        self.btn_create_tpl_m2.clicked.connect(self._on_create_template_xlsx)
        e_lay.addWidget(self.btn_pick_acc_m2)
        e_lay.addWidget(self.btn_create_tpl_m2)
        e_lay.addSpacing(4)
        e_lay.addWidget(QLabel("Kê khai:"))
        e_lay.addWidget(self.ed_excel_src_m2, 1)
        self.btn_pick_excel_src_m2 = QPushButton("Chọn...")
        self.btn_pick_excel_src_m2.clicked.connect(
            lambda: self._pick_dir(self.ed_excel_src_dir, "Chọn thư mục chứa file Excel kê khai")
        )
        e_lay.addWidget(self.btn_pick_excel_src_m2)
        m2_r1.addWidget(self.m2_excel_inputs, 1)
        m2_v.addLayout(m2_r1)

        # Optional slim 3-tier row for Mode 2 (ONLY shown when 3 cấp + EXCEL)
        self.m2_upper_row = QWidget()
        u2_lay = QHBoxLayout(self.m2_upper_row)
        u2_lay.setContentsMargins(0, 0, 0, 0)
        u2_lay.setSpacing(6)
        lbl_u2 = QLabel("TK Bí thư Cấp trên (3 cấp):")
        lbl_u2.setStyleSheet("font-weight: bold; color: #831843;")
        u2_lay.addWidget(lbl_u2)
        u2_lay.addWidget(self.ed_upper_sec_m2, 1)
        m2_v.addWidget(self.m2_upper_row)

        m2_r2 = QHBoxLayout()
        m2_r2.setSpacing(6)
        self.btn_preview = QPushButton("① Kiểm tra hàng đợi")
        self.btn_preview.setProperty("btnRole", "step1")
        self.btn_preview.setMinimumHeight(34)
        self.btn_preview.clicked.connect(self._on_preview_queue)

        self.btn_start = QPushButton("▶ ② Bắt đầu / Tiếp tục")
        self.btn_start.setProperty("btnRole", "primary")
        self.btn_start.setMinimumHeight(34)
        self.btn_start.setEnabled(False)
        self.btn_start.clicked.connect(self._on_start_run)

        self.btn_manual_add = QPushButton("+ Thêm thủ công")
        self.btn_manual_add.setMinimumHeight(34)
        self.btn_manual_add.setToolTip(
            "Nhập trực tiếp Mã hồ sơ + TK/MK Bí thư + TK/MK Nhập liệu (+ chọn file Excel hoặc để trống tự quét) "
            "để thêm/sửa nhanh 1 đơn vị ngay trên giao diện!"
        )
        self.btn_manual_add.clicked.connect(lambda: self._on_manual_add_unit(prefill=None))

        self.btn_run_selected = QPushButton("▷ Chạy chọn")
        self.btn_run_selected.setMinimumHeight(34)
        self.btn_run_selected.setEnabled(False)
        self.btn_run_selected.clicked.connect(self._on_run_selected)

        self.btn_remove_selected = QPushButton("✕ Bỏ chọn")
        self.btn_remove_selected.setMinimumHeight(34)
        self.btn_remove_selected.setEnabled(False)
        self.btn_remove_selected.clicked.connect(self._on_remove_selected)

        self.btn_rescan = QPushButton("↻ Quét mới")
        self.btn_rescan.setMinimumHeight(34)
        self.btn_rescan.clicked.connect(self._on_manual_rescan)

        for w in (
            self.btn_preview,
            self.btn_start,
            self.btn_manual_add,
            self.btn_run_selected,
            self.btn_remove_selected,
            self.btn_rescan,
        ):
            m2_r2.addWidget(w)
        m2_r2.addStretch()
        m2_r2.addWidget(self.chk_pipeline_parallel)
        m2_r2.addWidget(self.chk_continue_on_error)
        m2_v.addLayout(m2_r2)
        self.ctrl_stack.addWidget(p_m2)  # index 1

        # -------- PANEL 2: MODE 3 (Toàn trình) --------
        p_m3 = QWidget()
        m3_v = QVBoxLayout(p_m3)
        m3_v.setContentsMargins(0, 0, 0, 0)
        m3_v.setSpacing(7)

        m3_r1 = QHBoxLayout()
        m3_r1.setSpacing(5)
        m3_r1.addWidget(QLabel("Excel TK:"))
        m3_r1.addWidget(self.ed_acc_excel_m3, 1)
        self.btn_pick_acc_m3 = QPushButton("Chọn...")
        self.btn_pick_acc_m3.clicked.connect(self._pick_account_excel)
        self.btn_create_tpl_m3 = QPushButton("+ Mẫu")
        self.btn_create_tpl_m3.clicked.connect(self._on_create_template_xlsx)
        m3_r1.addWidget(self.btn_pick_acc_m3)
        m3_r1.addWidget(self.btn_create_tpl_m3)
        m3_r1.addSpacing(4)
        m3_r1.addWidget(QLabel("Kê khai:"))
        m3_r1.addWidget(self.ed_excel_src_dir, 1)
        self.btn_pick_excel_src = QPushButton("Chọn...")
        self.btn_pick_excel_src.clicked.connect(
            lambda: self._pick_dir(self.ed_excel_src_dir, "Chọn thư mục chứa file Excel kê khai")
        )
        m3_r1.addWidget(self.btn_pick_excel_src)
        m3_r1.addSpacing(4)
        m3_r1.addWidget(self.ed_filter_ward_m3)
        m3_v.addLayout(m3_r1)

        self.m3_upper_row = QWidget()
        u3_lay = QHBoxLayout(self.m3_upper_row)
        u3_lay.setContentsMargins(0, 0, 0, 0)
        u3_lay.setSpacing(6)
        lbl_u3 = QLabel("TK Bí thư Cấp trên (3 cấp):")
        lbl_u3.setStyleSheet("font-weight: bold; color: #831843;")
        u3_lay.addWidget(lbl_u3)
        u3_lay.addWidget(self.ed_upper_secretary, 1)
        m3_v.addWidget(self.m3_upper_row)

        m3_r2 = QHBoxLayout()
        m3_r2.setSpacing(6)
        self.btn_m3_preview = QPushButton("① Kiểm tra && Đối soát")
        self.btn_m3_preview.setProperty("btnRole", "step1")
        self.btn_m3_preview.setMinimumHeight(34)
        self.btn_m3_preview.clicked.connect(self._on_reconcile_and_materialize)

        self.btn_m3_run_full = QPushButton("▶ ② Chạy Toàn trình (Đổi MK → Ghép → Nhập liệu)")
        self.btn_m3_run_full.setProperty("btnRole", "primary")
        self.btn_m3_run_full.setMinimumHeight(34)
        self.btn_m3_run_full.clicked.connect(self._on_run_mode3_full_pipeline)

        self.btn_m3_run_sel = QPushButton("▷ Chạy chọn")
        self.btn_m3_run_sel.setMinimumHeight(34)
        self.btn_m3_run_sel.setEnabled(False)
        self.btn_m3_run_sel.clicked.connect(self._on_run_selected)

        self.btn_m3_remove = QPushButton("✕ Bỏ chọn")
        self.btn_m3_remove.setMinimumHeight(34)
        self.btn_m3_remove.setEnabled(False)
        self.btn_m3_remove.clicked.connect(self._on_remove_selected)

        for w in (self.btn_m3_preview, self.btn_m3_run_full, self.btn_m3_run_sel, self.btn_m3_remove):
            m3_r2.addWidget(w)
        m3_r2.addStretch()
        m3_r2.addWidget(self.chk_pipeline_parallel_m3)
        m3_r2.addWidget(self.chk_continue_on_error_m3)
        m3_v.addLayout(m3_r2)
        self.ctrl_stack.addWidget(p_m3)  # index 2

        cc_lay.addWidget(self.ctrl_stack)
        lay.addWidget(ctrl_card)

        # ---- Spacious Data Table + Collapsible Live Log Splitter ----
        self.ws_splitter = QSplitter(Qt.Orientation.Vertical)

        table_card = QFrame()
        table_card.setObjectName("tableCard")
        tc_lay = QVBoxLayout(table_card)
        tc_lay.setContentsMargins(0, 0, 0, 0)
        tc_lay.setSpacing(0)

        kpi_bar = QFrame()
        kpi_bar.setStyleSheet(
            "QFrame { background-color: #FFF7FA; border-bottom: 1px solid #F3D1DF; "
            "border-top-left-radius: 9px; border-top-right-radius: 9px; }"
        )
        kpi_row = QHBoxLayout(kpi_bar)
        kpi_row.setContentsMargins(10, 6, 10, 6)
        kpi_row.setSpacing(8)

        self.lbl_stats = QLabel("Sẵn sàng. Chọn quy trình ở thanh bên trái để bắt đầu.")
        self.lbl_stats.setStyleSheet("font-weight: bold; color: #5C1A38;")
        kpi_row.addWidget(self.lbl_stats, 1)

        self.ed_table_search = QLineEdit()
        self.ed_table_search.setPlaceholderText("🔍 Tìm nhanh tên đơn vị, mã, xã...")
        self.ed_table_search.setClearButtonEnabled(True)
        self.ed_table_search.setFixedWidth(215)
        self.ed_table_search.textChanged.connect(self._apply_table_filter)
        kpi_row.addWidget(self.ed_table_search)

        self.cmb_status_filter = QComboBox()
        self.cmb_status_filter.addItems(["Tất cả trạng thái", "Chờ xử lý", "Đang chạy", "Hoàn thành", "Lỗi"])
        self.cmb_status_filter.setFixedWidth(135)
        self.cmb_status_filter.currentIndexChanged.connect(self._apply_table_filter)
        kpi_row.addWidget(self.cmb_status_filter)

        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedWidth(165)
        kpi_row.addWidget(self.progress)
        tc_lay.addWidget(kpi_bar)

        self.table = QTableWidget(0, 11)
        self._configure_queue_table_headers()
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._on_table_context_menu)
        self.table.cellDoubleClicked.connect(self._on_table_double_clicked)
        tc_lay.addWidget(self.table, 1)

        # Collapsible Live Log Card
        self.log_card = QFrame()
        self.log_card.setObjectName("logCard")
        lc_lay = QVBoxLayout(self.log_card)
        lc_lay.setContentsMargins(0, 0, 0, 0)
        lc_lay.setSpacing(0)

        log_hdr = QFrame()
        log_hdr.setStyleSheet(
            "QFrame { background-color: #FFF4F8; border-bottom: 1px solid #F3D1DF; "
            "border-top-left-radius: 9px; border-top-right-radius: 9px; }"
        )
        lh_lay = QHBoxLayout(log_hdr)
        lh_lay.setContentsMargins(10, 4, 8, 4)
        lbl_log_t = QLabel("Nhật ký hoạt động trực tiếp (mật khẩu tự động ẩn)")
        lbl_log_t.setStyleSheet("color: #6B1E40; font-weight: bold; font-size: 8.5pt;")
        lh_lay.addWidget(lbl_log_t)
        lh_lay.addStretch()

        log_btn_css = (
            "QPushButton { background-color: #FFFFFF; color: #6B1E40; border: 1px solid #F1C4D7; "
            "border-radius: 5px; padding: 2px 9px; font-size: 8pt; } "
            "QPushButton:hover { background-color: #FCE3EE; border-color: #E896B8; }"
        )
        btn_clear_log = QPushButton("Xóa nhật ký")
        btn_clear_log.setStyleSheet(log_btn_css)
        btn_clear_log.clicked.connect(lambda: self.log_box.clear())
        btn_open_log = QPushButton("Mở file log")
        btn_open_log.setStyleSheet(log_btn_css)
        btn_open_log.clicked.connect(self._on_open_log_file)
        self.btn_toggle_log = QPushButton("▾ Thu gọn")
        self.btn_toggle_log.setStyleSheet(log_btn_css)
        self.btn_toggle_log.clicked.connect(self._on_toggle_log_panel)
        lh_lay.addWidget(btn_clear_log)
        lh_lay.addWidget(btn_open_log)
        lh_lay.addWidget(self.btn_toggle_log)
        lc_lay.addWidget(log_hdr)

        self.log_box = QPlainTextEdit()
        self.log_box.setObjectName("liveLogBox")
        self.log_box.setReadOnly(True)
        self.log_box.setMaximumBlockCount(4000)
        self.log_box.setFont(QFont("Consolas", 9))
        lc_lay.addWidget(self.log_box, 1)

        self.ws_splitter.addWidget(table_card)
        self.ws_splitter.addWidget(self.log_card)
        self.ws_splitter.setSizes([520, 175])
        lay.addWidget(self.ws_splitter, 1)
        return page

    # ------------------------------------------------------------------
    # Navigation, Header Titles, Settings Dialog, Collapsible Log
    # ------------------------------------------------------------------
    def _on_toggle_log_panel(self) -> None:
        sizes = self.ws_splitter.sizes()
        if not self._log_collapsed:
            if len(sizes) == 2 and sizes[1] > 40:
                self._last_log_height = sizes[1]
            self.log_box.setVisible(False)
            self.log_card.setMaximumHeight(34)
            self.btn_toggle_log.setText("▸ Mở rộng")
            self._log_collapsed = True
        else:
            self.log_card.setMaximumHeight(16777215)
            self.log_box.setVisible(True)
            total = sum(sizes) or 700
            h_log = min(max(130, self._last_log_height), max(150, total // 2))
            self.ws_splitter.setSizes([max(260, total - h_log), h_log])
            self.btn_toggle_log.setText("▾ Thu gọn")
            self._log_collapsed = False

    def _on_open_settings(self) -> None:
        if self._is_busy:
            QMessageBox.information(self, "Đang chạy", "Hãy chờ chạy xong hoặc bấm DỪNG KHẨN CẤP trước khi thay đổi cài đặt.")
            return
        if self._settings_dialog.exec():
            self._collect_config()
            self._refresh_m1_flags_badge()
            self.bridge.log_signal.emit("INFO", "[Cài đặt] Đã lưu cấu hình hệ thống mới.")

    def _refresh_m1_flags_badge(self) -> None:
        parts = []
        if self.chk_acc_dryrun.isChecked():
            parts.append("Dry-run")
        if self.chk_acc_retry.isChecked():
            parts.append("Chạy lại lỗi")
        if self.chk_must_change_reset.isChecked():
            parts.append("Reset Phải đổi MK")
        if self._m1_excluded_rows:
            parts.append(f"Bỏ {len(self._m1_excluded_rows)} dòng")
        if parts:
            self.lbl_m1_flags.setText(" • ".join(parts))
            self.lbl_m1_flags.setVisible(True)
        else:
            self.lbl_m1_flags.setVisible(False)

    def _select_nav_page(self, nav_key: str) -> None:
        if self._is_busy:
            self._restore_active_nav_checked()
            return
        self._active_nav_key = nav_key
        if nav_key == "RAW":
            self.btn_nav_raw.setChecked(True)
            self.main_stack.setCurrentIndex(0)
            self._update_header_title()
        else:
            self._set_mode(AppMode(nav_key))

    def _restore_active_nav_checked(self) -> None:
        if self._active_nav_key == "RAW":
            self.btn_nav_raw.setChecked(True)
        else:
            self._mode_buttons[self._current_mode].setChecked(True)

    def _update_header_title(self) -> None:
        is_3 = self._hierarchy_levels == 3
        tier_tag = "3 cấp (2 Bí thư)" if is_3 else "2 cấp (1 Bí thư)"
        if self._active_nav_key == "RAW":
            self.lbl_page_title.setText("📦 0. Chuẩn hóa dữ liệu thô (ZIP / Thư mục bất kỳ)")
            self.lbl_page_subtitle.setText(
                "Lọc tự động file kê khai 10 biểu VTVL, chống trùng SHA-256, giữ nguyên 100% file gốc & tạo Excel chuẩn (100% offline)."
            )
            return

        if self._current_mode == AppMode.ACCOUNT_SETUP:
            self.lbl_page_title.setText(f"🔑 1. Lấy & đổi mật khẩu TK/MK · {tier_tag}")
            self.lbl_page_subtitle.setText(
                "Chọn file Excel TK → ① Xem trước → ② Bắt đầu, hoặc chọn riêng từng dòng (kể cả dòng đã SUCCESS) để bấm '▷ Chạy dòng chọn'."
            )
        elif self._current_mode == AppMode.DATA_ENTRY:
            if self._data_entry_source == "EXCEL":
                self.lbl_page_title.setText(f"📋 2. Nhập liệu hồ sơ (Từ Excel TK/MK) · {tier_tag}")
                self.lbl_page_subtitle.setText(
                    "Ghép Excel TK/MK + Thư mục kê khai → ① Ghép & Kiểm tra → ② Bắt đầu (hoặc bấm '+ Thêm thủ công' để nạp nhanh 1 đơn vị)."
                )
            else:
                lines_txt = "4 dòng" if is_3 else "3 dòng"
                self.lbl_page_title.setText(f"📋 2. Nhập liệu hồ sơ (Thư mục DU_LIEU) · {tier_tag}")
                self.lbl_page_subtitle.setText(
                    f"Đọc thư mục DU_LIEU (thong_tin.txt {lines_txt} + 1 file .xlsx) → ① Kiểm tra → ② Bắt đầu (hoặc '+ Thêm thủ công')."
                )
        else:
            self.lbl_page_title.setText(f"🚀 3. Toàn trình (Đổi MK → Ghép → Nhập liệu) · {tier_tag}")
            self.lbl_page_subtitle.setText(
                "Chạy khép kín: Tự lấy/đổi MK (Pha 1–2) → Đối soát & ghép file (Pha 2.5) → Nhập liệu, duyệt & đóng gói (Pha 3)."
            )

    def _sync_input_visibility(self) -> None:
        is_m1 = self._current_mode == AppMode.ACCOUNT_SETUP
        is_m2 = self._current_mode == AppMode.DATA_ENTRY
        is_m3 = self._current_mode == AppMode.FULL_PIPELINE
        m2_excel = is_m2 and (self._data_entry_source == "EXCEL")

        if is_m1:
            self.ctrl_stack.setCurrentIndex(0)
        elif is_m2:
            self.ctrl_stack.setCurrentIndex(1)
        else:
            self.ctrl_stack.setCurrentIndex(2)

        self.m2_folder_inputs.setVisible(not m2_excel)
        self.m2_excel_inputs.setVisible(m2_excel)
        self.m2_upper_row.setVisible(m2_excel and self._hierarchy_levels == 3)
        self.m3_upper_row.setVisible(self._hierarchy_levels == 3)

        if m2_excel:
            self.btn_preview.setText("① Ghép && Kiểm tra")
            self.btn_preview.setToolTip(
                "Đối soát File Excel TK/MK với Thư mục kê khai → ghép vào thư mục tạm và nạp thẳng hàng đợi (không đổi MK)."
            )
        else:
            self.btn_preview.setText("① Kiểm tra hàng đợi")
            self.btn_preview.setToolTip("Quét & kiểm tra toàn bộ thư mục con trong DU_LIEU trước khi chạy.")

        self._refresh_m1_flags_badge()
        self._update_header_title()

    def _set_mode(self, mode: AppMode) -> None:
        if self._is_busy:
            self._restore_active_nav_checked()
            return
        self._current_mode = mode
        self._active_nav_key = mode.value
        self._mode_buttons[mode].setChecked(True)
        self.main_stack.setCurrentIndex(1)
        self._sync_input_visibility()

        is_m1 = mode == AppMode.ACCOUNT_SETUP
        is_m2 = mode == AppMode.DATA_ENTRY
        if is_m1:
            self._configure_account_table_headers()
            if self.ed_acc_excel.text().strip() and Path(self.ed_acc_excel.text().strip()).exists():
                self._reload_account_excel_table()
            else:
                self.table.setRowCount(0)
                self._m1_loaded_rows = []
                self._update_mode1_selection_buttons()
                self.lbl_stats.setText("Chế độ 1 (Đổi TK/MK): Chọn File Excel tài khoản (.xlsx) hoặc bấm '+ Tạo mẫu'.")
        else:
            self._configure_queue_table_headers()
            if self._validated_units or self._preview_issues:
                self._render_preview_table(self._validated_units, self._preview_issues)
            elif self._state_manager is not None:
                self._refresh_table_from_state()
            else:
                self.table.setRowCount(0)
                if is_m2:
                    if self._data_entry_source == "EXCEL":
                        self.lbl_stats.setText("Chế độ 2 (Excel TK/MK): Chọn Excel TK + Thư mục kê khai → bấm '① Ghép & Kiểm tra'.")
                    else:
                        self.lbl_stats.setText("Chế độ 2 (DU_LIEU): Bấm '① Kiểm tra hàng đợi' hoặc '+ Thêm thủ công' để bắt đầu.")
                else:
                    self.lbl_stats.setText("Chế độ 3 (Toàn trình): Chọn Excel TK + Thư mục kê khai → bấm '② Chạy Toàn trình'.")

        self._collect_config()

    def _set_data_entry_source(self, source: str, emit_log: bool = True) -> None:
        if self._is_busy:
            self.btn_src_excel.setChecked(self._data_entry_source == "EXCEL")
            self.btn_src_folder.setChecked(self._data_entry_source != "EXCEL")
            return
        src_clean = "EXCEL" if str(source).strip().upper() == "EXCEL" else "FOLDER"
        changed = src_clean != self._data_entry_source
        self._data_entry_source = src_clean
        self.btn_src_excel.setChecked(src_clean == "EXCEL")
        self.btn_src_folder.setChecked(src_clean == "FOLDER")
        self._sync_input_visibility()
        self._collect_config()

        src_lbl = "Excel TK/MK + Thư mục kê khai" if src_clean == "EXCEL" else "Thư mục DU_LIEU chuẩn"
        if emit_log and changed:
            self.bridge.log_signal.emit("INFO", f"[Cấu hình] Nguồn đầu vào Chế độ 2: {src_lbl}.")
        if changed:
            self._queue_manager = None
        if changed and (self._validated_units or self._preview_issues):
            self._validated_units.clear()
            self._preview_issues.clear()
            self._excluded_folders.clear()
            self._update_queue_selection_buttons()
            btn_name = "① Ghép & Kiểm tra" if src_clean == "EXCEL" else "① Kiểm tra hàng đợi"
            self.lbl_stats.setText(f"Đã đổi nguồn sang {src_lbl}. Bấm '{btn_name}' để nạp lại hàng đợi.")

    def _set_hierarchy_levels(self, levels: int, emit_log: bool = True) -> None:
        if self._is_busy:
            self.btn_tier_3.setChecked(self._hierarchy_levels == 3)
            self.btn_tier_2.setChecked(self._hierarchy_levels != 3)
            return
        levels = 3 if int(levels) == 3 else 2
        changed = levels != self._hierarchy_levels
        self._hierarchy_levels = levels
        self.btn_tier_3.setChecked(levels == 3)
        self.btn_tier_2.setChecked(levels == 2)
        self._sync_input_visibility()
        self._collect_config()

        mode_txt = "3 CẤP (2 TK Bí thư + 1 TK Nhập liệu)" if levels == 3 else "2 CẤP (1 TK Bí thư + 1 TK Nhập liệu)"
        if emit_log and changed:
            self.bridge.log_signal.emit("INFO", f"[Cấu hình] Đã chuyển loại cấp: {mode_txt}.")
        if changed:
            self._queue_manager = None
        if self._current_mode == AppMode.ACCOUNT_SETUP and self._active_nav_key != "RAW":
            self._reload_account_excel_table()
        elif changed and self._validated_units:
            self._validated_units.clear()
            self._preview_issues.clear()
            self._update_queue_selection_buttons()
            self.lbl_stats.setText(f"Đã đổi sang {mode_txt}. Bấm Kiểm tra lại hàng đợi trước khi chạy.")

    # ------------------------------------------------------------------
    # PAGE 0: Raw Data Normalizer Handlers
    # ------------------------------------------------------------------
    def _update_raw_sources_label(self) -> None:
        if not self._raw_sources:
            self.lbl_raw_sources.setText("Chưa chọn nguồn — bấm '+ Chọn file ZIP' hoặc '+ Chọn thư mục' để bắt đầu.")
            self.lbl_raw_sources.setToolTip("")
            return
        names = [Path(s).name for s in self._raw_sources]
        preview = ", ".join(names[:3])
        if len(names) > 3:
            preview += f" (+{len(names) - 3} nguồn khác)"
        self.lbl_raw_sources.setText(f"Đã chọn {len(self._raw_sources)} nguồn: {preview}")
        self.lbl_raw_sources.setToolTip("\n".join(self._raw_sources))

    def _on_raw_add_zips(self) -> None:
        files, _ = QFileDialog.getOpenFileNames(
            self,
            "Chọn 1 hoặc nhiều file nén ZIP / RAR / 7Z / Excel kê khai",
            str(Path.home() / "Downloads"),
            "Gói dữ liệu (*.zip *.rar *.7z *.xlsx);;Tất cả (*.*)",
        )
        if not files:
            return
        for f in files:
            if f not in self._raw_sources:
                self._raw_sources.append(f)
        self._update_raw_sources_label()

    def _on_raw_add_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self, "Chọn thư mục chứa dữ liệu thô", str(Path.home() / "Downloads")
        )
        if not chosen:
            return
        if chosen not in self._raw_sources:
            self._raw_sources.append(chosen)
        self._update_raw_sources_label()

    def _on_raw_clear_sources(self) -> None:
        self._raw_sources.clear()
        self._raw_records.clear()
        self._raw_ignored.clear()
        self._update_raw_sources_label()
        self._render_raw_tables()
        self.btn_raw_export.setEnabled(False)
        self.lbl_raw_kpi.setText("Đã xóa danh sách nguồn.")

    def _on_raw_scan(self) -> None:
        if self._is_busy:
            return
        if not self._raw_sources:
            QMessageBox.information(
                self, "Chưa chọn nguồn", "Hãy bấm '+ Chọn file ZIP' hoặc '+ Chọn thư mục' trước khi quét."
            )
            return

        cfg = self._collect_config()
        sources_copy = list(self._raw_sources)
        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_raw_kpi.setText("Đang quét, lọc 10 biểu VTVL & kiểm tra SHA-256... Vui lòng chờ...")

        def _worker():
            try:
                res = scan_raw_sources(sources_copy, expected_period=cfg.period_label)
                self.bridge.raw_scan_done_signal.emit(res, "")
            except Exception as exc:
                self.bridge.raw_scan_done_signal.emit(None, str(exc))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_raw_scan_done(self, scan_res: Optional[RawScanResult], err: str) -> None:
        self._set_controls_running(False)
        if err or scan_res is None:
            self.lbl_raw_kpi.setText("Quét dữ liệu thô thất bại.")
            QMessageBox.critical(self, "Lỗi quét dữ liệu thô", err or "Không thể quét nguồn dữ liệu.")
            return

        self._raw_records = list(scan_res.records)
        self._raw_ignored = list(scan_res.ignored_files)
        self._render_raw_tables()
        self.btn_raw_export.setEnabled(len(self._raw_records) > 0)
        self.lbl_raw_kpi.setText(scan_res.summary_text)

        if scan_res.conflict_count > 0:
            QMessageBox.warning(
                self,
                "Phát hiện mã hồ sơ trùng khác nội dung",
                f"{scan_res.summary_text}\n\n"
                f"Có {scan_res.conflict_count} bản ghi màu ĐỎ bị trùng Mã hồ sơ nhưng khác nội dung (SHA-256 khác nhau).\n"
                f"Bấm vào thẻ 'Trùng & Lỗi' để so sánh số dòng A1/D2, nguồn gốc rồi tick chọn ĐÚNG 1 bản cho mỗi mã trước khi Xuất!",
            )
        elif scan_res.warnings:
            QMessageBox.information(self, "Lưu ý khi quét", "\n".join(scan_res.warnings))

    def _set_raw_filter(self, mode: str) -> None:
        self._raw_filter_mode = mode
        self._render_raw_tables()

    def _render_raw_tables(self) -> None:
        # Update filter counts
        tot = len(self._raw_records)
        ok_w = sum(1 for r in self._raw_records if r.status in (RawNormStatus.VALID, RawNormStatus.WARNING))
        c_err = sum(1 for r in self._raw_records if r.status in (RawNormStatus.DUPLICATE_CONFLICT, RawNormStatus.ERROR))
        ign_n = len(self._raw_ignored)

        self.btn_raw_flt_all.setText(f"Tất cả ({tot})")
        self.btn_raw_flt_ok.setText(f"Hợp lệ && Cảnh báo ({ok_w})")
        self.btn_raw_flt_err.setText(f"Trùng && Lỗi ({c_err})")
        self.btn_raw_flt_ign.setText(f"File phụ đã loại ({ign_n})")

        q = (self.ed_raw_search.text() or "").strip().lower()

        if self._raw_filter_mode == "IGNORED":
            self.raw_table_stack.setCurrentIndex(1)
            filtered_ig = [
                ig for ig in self._raw_ignored
                if not q or q in f"{ig.file_name} {ig.reason} {ig.source_label}".lower()
            ]
            self.raw_ignored_table.setRowCount(len(filtered_ig))
            for idx, ig in enumerate(filtered_ig):
                sz_txt = f"{ig.size_bytes / 1024:.1f} KB" if ig.size_bytes >= 1024 else f"{ig.size_bytes} B"
                for c, val in enumerate((str(idx + 1), ig.file_name, ig.reason, sz_txt, ig.source_label)):
                    self.raw_ignored_table.setItem(idx, c, QTableWidgetItem(val))
            return

        self.raw_table_stack.setCurrentIndex(0)
        visible_recs: List[RawFileRecord] = []
        for rec in self._raw_records:
            if self._raw_filter_mode == "OK_WARN" and rec.status not in (RawNormStatus.VALID, RawNormStatus.WARNING):
                continue
            if self._raw_filter_mode == "CONFLICT_ERR" and rec.status not in (RawNormStatus.DUPLICATE_CONFLICT, RawNormStatus.ERROR):
                continue
            if q:
                hay = f"{rec.doc_code} {rec.ward} {rec.unit_name} {rec.file_name} {rec.source_label} {rec.note}".lower()
                if q not in hay:
                    continue
            visible_recs.append(rec)

        # Count how many copies are selected per conflict group for clear visual feedback
        sel_count_by_code: Dict[str, int] = {}
        for rec in self._raw_records:
            if rec.selected and rec.doc_code:
                k = rec.doc_code.strip().upper()
                sel_count_by_code[k] = sel_count_by_code.get(k, 0) + 1

        self._raw_table_updating = True
        try:
            self.raw_table.setRowCount(len(visible_recs))
            status_labels = {
                RawNormStatus.VALID: "🟢 Hợp lệ",
                RawNormStatus.WARNING: "🟡 Cảnh báo",
                RawNormStatus.DUPLICATE_CONFLICT: "🔴 Trùng khác nội dung",
                RawNormStatus.ERROR: "❌ Lỗi 10 biểu / B1",
            }
            for row_i, rec in enumerate(visible_recs):
                code_k = rec.doc_code.strip().upper()
                if rec.status == RawNormStatus.ERROR:
                    bg = QColor("#FDECEC")
                elif rec.status == RawNormStatus.DUPLICATE_CONFLICT:
                    cnt = sel_count_by_code.get(code_k, 0)
                    bg = QColor("#E6F7EC") if (rec.selected and cnt == 1) else QColor("#FDECEC")
                elif rec.status == RawNormStatus.WARNING:
                    bg = QColor("#FEF9E2")
                else:
                    bg = QColor("#EEFBF2")

                chk_item = QTableWidgetItem("")
                chk_item.setData(Qt.ItemDataRole.UserRole, rec.record_id)
                if rec.status == RawNormStatus.ERROR:
                    chk_item.setFlags(Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEnabled)
                else:
                    chk_item.setFlags(
                        Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
                    )
                    chk_item.setCheckState(Qt.CheckState.Checked if rec.selected else Qt.CheckState.Unchecked)
                chk_item.setBackground(bg)
                self.raw_table.setItem(row_i, 0, chk_item)

                row_vals = [
                    status_labels.get(rec.status, rec.status.value),
                    rec.doc_code,
                    rec.ward,
                    rec.unit_name,
                    rec.file_name,
                    rec.period_text,
                    f"{rec.a1_rows} / {rec.d2_rows}" if (rec.a1_rows or rec.d2_rows) else "",
                    rec.short_sha,
                    f"{rec.note}  [{rec.source_label}]" if rec.note else rec.source_label,
                ]
                for offset, text in enumerate(row_vals, start=1):
                    it = QTableWidgetItem(text)
                    it.setBackground(bg)
                    # Only columns 2 (Mã hồ sơ), 3 (Xã/phường), 4 (Đơn vị) are inline-editable!
                    if offset not in (2, 3, 4):
                        it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                    self.raw_table.setItem(row_i, offset, it)
        finally:
            self._raw_table_updating = False

    def _on_raw_item_changed(self, item: QTableWidgetItem) -> None:
        if self._raw_table_updating:
            return
        row = item.row()
        col = item.column()
        chk = self.raw_table.item(row, 0)
        if chk is None:
            return
        rec_id = chk.data(Qt.ItemDataRole.UserRole)
        rec = next((r for r in self._raw_records if r.record_id == rec_id), None)
        if rec is None:
            return

        if col == 0:
            rec.selected = item.checkState() == Qt.CheckState.Checked
            if rec.status == RawNormStatus.DUPLICATE_CONFLICT:
                self._render_raw_tables()
        elif col == 2:
            rec.doc_code = item.text().strip().upper()
        elif col == 3:
            rec.ward = item.text().strip()
        elif col == 4:
            rec.unit_name = item.text().strip()

    def _on_raw_export(self) -> None:
        if self._is_busy or not self._raw_records:
            return
        selected, errs = validate_export_selection(self._raw_records)
        if errs:
            QMessageBox.warning(
                self,
                "Chưa thể xuất bộ chuẩn",
                "Vui lòng kiểm tra lại các mục sau trước khi xuất:\n\n• " + "\n• ".join(errs),
            )
            return

        default_out = str(get_app_base_dir() / "DU_LIEU_CHUAN_HOA")
        out_dir = QFileDialog.getExistingDirectory(
            self, "Chọn thư mục lưu bộ dữ liệu đã chuẩn hóa (EXCEL_KE_KHAI + DS_TaiKhoan_Chuan.xlsx)", default_out
        )
        if not out_dir:
            return

        tpl_mode = "DATA_ENTRY" if self.cmb_raw_tpl_mode.currentIndex() == 1 else "ACCOUNT_SETUP"
        target_pwd = self.ed_raw_new_pwd.text().strip()
        recs_copy = list(self._raw_records)
        ign_copy = list(self._raw_ignored)

        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_raw_kpi.setText(f"Đang xuất {len(selected)} file gốc (kiểm tra SHA-256 từng file)...")

        def _worker():
            try:
                exp = export_normalized_bundle(
                    records=recs_copy,
                    output_dir=out_dir,
                    ignored_files=ign_copy,
                    target_new_password=target_pwd,
                    template_mode=tpl_mode,
                )
                self.bridge.raw_export_done_signal.emit(exp, "")
            except Exception as exc:
                self.bridge.raw_export_done_signal.emit(None, str(exc))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_raw_export_done(self, exp: Optional[RawExportResult], err: str) -> None:
        self._set_controls_running(False)
        if err or exp is None:
            self.lbl_raw_kpi.setText("Xuất bộ chuẩn thất bại.")
            QMessageBox.critical(self, "Lỗi xuất bộ dữ liệu chuẩn", err or "Không thể xuất bộ dữ liệu chuẩn.")
            return

        # Auto-populate paths straight into Modes 1, 2 (Excel), and 3!
        self.ed_acc_excel.setText(str(exp.account_excel_path))
        self.ed_excel_src_dir.setText(str(exp.excel_dir))
        self._collect_config()
        self.lbl_raw_kpi.setText(
            f"✓ Đã xuất {exp.exported_count} file nguyên bản (SHA-256 ĐẠT 100%) → {exp.output_dir}"
        )

        warn_txt = ("\n\nLưu ý:\n• " + "\n• ".join(exp.warnings)) if exp.warnings else ""
        is_m2_tpl = self.cmb_raw_tpl_mode.currentIndex() == 1
        next_step = "2. Nhập liệu (nguồn Excel TK/MK)" if is_m2_tpl else "1. Đổi TK/MK"
        ans = QMessageBox.question(
            self,
            "Đã chuẩn hóa & nạp vào Tool thành công!",
            f"Đã xuất thành công {exp.exported_count} file kê khai gốc (đối chiếu SHA-256 khớp 100% từng byte)!\n\n"
            f"• Thư mục Excel kê khai: {exp.excel_dir}\n"
            f"• File Excel danh sách: {exp.account_excel_path}{warn_txt}\n\n"
            f"Tool đã tự động điền sẵn 2 đường dẫn này. Chuyển ngay sang trang '{next_step}'?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans == QMessageBox.StandardButton.Yes:
            if is_m2_tpl:
                self._set_data_entry_source("EXCEL", emit_log=False)
                self._set_mode(AppMode.DATA_ENTRY)
            else:
                self._set_mode(AppMode.ACCOUNT_SETUP)

    # ------------------------------------------------------------------
    # Common File Pickers & Config Persistence
    # ------------------------------------------------------------------
    def _pick_dir(self, line_edit: QLineEdit, title: str) -> None:
        chosen = QFileDialog.getExistingDirectory(self, title, line_edit.text() or str(get_app_base_dir()))
        if chosen:
            line_edit.setText(chosen)

    def _pick_account_excel(self) -> None:
        cur = self.ed_acc_excel.text().strip()
        initial = str(Path(cur).parent) if cur else str(get_app_base_dir())
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Excel danh sách tài khoản (.xlsx)", initial, "Excel Workbook (*.xlsx)"
        )
        if chosen:
            self.ed_acc_excel.setText(chosen)
            self._m1_excluded_rows.clear()
            self._collect_config()
            if self._current_mode == AppMode.ACCOUNT_SETUP and self._active_nav_key != "RAW":
                self._reload_account_excel_table()

    def _on_create_template_xlsx(self) -> None:
        is_m2 = self._current_mode == AppMode.DATA_ENTRY
        tpl_mode = "DATA_ENTRY" if is_m2 else "ACCOUNT_SETUP"
        default_name = "VTVL_Mau_NhapLieu_CD2.xlsx" if is_m2 else "VTVL_Mau_DoiMK_ToanTrinh_CD1_3.xlsx"
        mode_desc = (
            "Chế độ 2 — Nhập liệu (tô màu B–D & F–I)"
            if is_m2
            else "Chế độ 1 & 3 — Lấy/Đổi MK & Toàn trình (tô màu B–D & F, H, J)"
        )
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            f"Lưu file Excel mẫu — {mode_desc}",
            str(get_app_base_dir() / default_name),
            "Excel Workbook (*.xlsx)",
        )
        if not save_path:
            return
        try:
            dest = create_account_template_xlsx(save_path, template_mode=tpl_mode)
            self.ed_acc_excel.setText(str(dest))
            self._collect_config()
            self.bridge.log_signal.emit("INFO", f"[Excel mẫu] Đã tạo file mẫu ({mode_desc}) tại: {dest}")
            ans = QMessageBox.question(
                self,
                "Đã tạo file Excel mẫu",
                f"Đã tạo thành công file Excel mẫu tại:\n{dest}\n\nMở file ngay để nhập dữ liệu?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if ans == QMessageBox.StandardButton.Yes:
                os.startfile(str(dest))
        except Exception as exc:
            QMessageBox.critical(self, "Lỗi tạo file Excel mẫu", str(exc))

    def _on_open_account_excel(self) -> None:
        p = self.ed_acc_excel.text().strip()
        if not p or not Path(p).exists():
            QMessageBox.warning(self, "Chưa có file", "Hãy chọn file Excel tài khoản (.xlsx) hợp lệ trước.")
            return
        os.startfile(p)

    def _on_open_data_dir(self) -> None:
        path = Path(self.ed_data_dir.text().strip() or str(get_app_base_dir() / "DU_LIEU"))
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(str(path))

    def _on_open_log_file(self) -> None:
        rep_dir = Path(self.ed_report_dir.text().strip() or str(get_app_base_dir() / "BAO_CAO"))
        log_file = rep_dir / "nhat_ky_chay.log"
        if log_file.exists():
            os.startfile(str(log_file))
        else:
            QMessageBox.information(self, "Chưa có file nhật ký", f"Chưa có file nhật ký tại:\n{log_file}")

    def _uses_excel_staging(self) -> bool:
        return (
            self._current_mode == AppMode.FULL_PIPELINE
            or (self._current_mode == AppMode.DATA_ENTRY and self._data_entry_source == "EXCEL")
        )

    def _active_queue_data_dir(self, cfg: Optional[RunConfig] = None) -> str:
        c = cfg or self.config
        if self._uses_excel_staging():
            return (c.excel_staging_dir or str(get_app_base_dir() / "DU_LIEU_GHEP")).strip()
        return (c.data_root_dir or str(get_app_base_dir() / "DU_LIEU")).strip()

    def _load_config_into_ui(self) -> None:
        base_dir = get_app_base_dir()
        self.ed_data_dir.setText(self.config.data_root_dir or str(base_dir / "DU_LIEU"))
        self.ed_data_dir_adv.setText(self.config.excel_staging_dir or str(base_dir / "DU_LIEU_GHEP"))
        self.ed_report_dir.setText(self.config.report_root_dir or str(base_dir / "BAO_CAO"))
        self.ed_desktop_exe.setText(self.config.desktop_exe_path)
        self.ed_web_url.setText(self.config.web_url)
        self.ed_period.setText(self.config.period_label)
        self.ed_reason.setText(self.config.return_reason)
        self.sp_retries.setValue(self.config.max_retries)
        self.sp_timeout.setValue(self.config.action_timeout_sec)
        self.sp_stability.setValue(self.config.folder_stability_sec)
        self.sp_cdp.setValue(self.config.cdp_port)
        self._hierarchy_levels = 3 if int(getattr(self.config, "hierarchy_levels", 2)) == 3 else 2
        self.btn_tier_3.setChecked(self._hierarchy_levels == 3)
        self.btn_tier_2.setChecked(self._hierarchy_levels == 2)
        self._data_entry_source = (
            "EXCEL"
            if str(getattr(self.config, "data_entry_input_source", "FOLDER") or "FOLDER").strip().upper() == "EXCEL"
            else "FOLDER"
        )
        self.btn_src_excel.setChecked(self._data_entry_source == "EXCEL")
        self.btn_src_folder.setChecked(self._data_entry_source == "FOLDER")
        self.ed_upper_secretary.setText(getattr(self.config, "upper_secretary_line", "") or "")
        self.chk_chrome.setChecked(self.config.use_installed_chrome)
        self.chk_headless.setChecked(self.config.headless_web)
        self.chk_continue_on_error.setChecked(self.config.continue_on_unit_error)
        self.chk_pipeline_parallel.setChecked(bool(getattr(self.config, "pipeline_parallel", False)))

        self.ed_acc_excel.setText(self.config.account_excel_path)
        self.ed_excel_src_dir.setText(self.config.excel_source_dir)
        self.ed_admin_user.setText(getattr(self.config, "admin_username", "") or "")
        self.ed_admin_pass.setText(getattr(self.config, "admin_password", "") or "")
        self.ed_filter_ward.setText(self.config.filter_ward)
        self.chk_acc_retry.setChecked(self.config.retry_failed_accounts)
        self.chk_acc_dryrun.setChecked(self.config.dry_run_accounts)
        self.chk_must_change_reset.setChecked(self.config.must_change_reset)

        try:
            saved_mode = AppMode(self.config.app_mode)
        except Exception:
            saved_mode = AppMode.DATA_ENTRY
        self._set_mode(saved_mode)

    def _collect_config(self) -> RunConfig:
        cdp_port = self.sp_cdp.value()
        cfg = RunConfig(
            data_root_dir=self.ed_data_dir.text().strip(),
            report_root_dir=self.ed_report_dir.text().strip(),
            web_url=self.ed_web_url.text().strip(),
            desktop_exe_path=self.ed_desktop_exe.text().strip(),
            period_label=self.ed_period.text().strip(),
            return_reason=self.ed_reason.text().strip(),
            explanation_text=self.ed_reason.text().strip(),
            cdp_port=cdp_port,
            action_timeout_sec=self.sp_timeout.value(),
            max_retries=self.sp_retries.value(),
            folder_stability_sec=self.sp_stability.value(),
            headless_web=self.chk_headless.isChecked(),
            use_installed_chrome=self.chk_chrome.isChecked(),
            continue_on_unit_error=self.chk_continue_on_error.isChecked(),
            pipeline_parallel=self.chk_pipeline_parallel.isChecked(),
            use_secretary_account=True,
            hierarchy_levels=self._hierarchy_levels,
            upper_secretary_line=self.ed_upper_secretary.text().strip(),
            app_mode=self._current_mode.value,
            data_entry_input_source=self._data_entry_source,
            excel_staging_dir=self.ed_data_dir_adv.text().strip() or str(get_app_base_dir() / "DU_LIEU_GHEP"),
            account_excel_path=self.ed_acc_excel.text().strip(),
            excel_source_dir=self.ed_excel_src_dir.text().strip(),
            filter_ward=self.ed_filter_ward.text().strip(),
            retry_failed_accounts=self.chk_acc_retry.isChecked(),
            dry_run_accounts=self.chk_acc_dryrun.isChecked(),
            must_change_reset=self.chk_must_change_reset.isChecked(),
            admin_cdp_url=f"http://127.0.0.1:{cdp_port}",
            admin_username=self.ed_admin_user.text().strip(),
            admin_password=self.ed_admin_pass.text(),
        )
        self.config = cfg
        save_config(cfg)
        return cfg

    def _append_log(self, _level: str, message: str) -> None:
        self.log_box.appendPlainText(message)

    def _init_managers(self, data_root_override: Optional[str] = None) -> None:
        cfg = self._collect_config()
        active_data_root = (data_root_override or self._active_queue_data_dir(cfg)).strip()
        self._report_manager = ReportManager(cfg.report_root_dir)
        self._state_manager = StateManager(self._report_manager.state_file)
        self._queue_manager = QueueManager(
            active_data_root,
            cfg.period_label,
            self._state_manager,
            stability_seconds=cfg.folder_stability_sec,
            hierarchy_levels=cfg.hierarchy_levels,
        )

    def _validate_upper_secretary_if_3tier(self, cfg: RunConfig) -> bool:
        if cfg.hierarchy_levels != 3:
            return True
        raw_up = (cfg.upper_secretary_line or "").strip()
        if not raw_up:
            QMessageBox.warning(
                self,
                "Thiếu TK Bí thư Cấp trên (3 cấp)",
                "Bạn đang chọn '3 cấp (2 Bí thư)'. Vui lòng điền 1 dòng 'TK_bi_thu_cap_tren | MatKhau' trước khi chạy.",
            )
            return False
        try:
            parse_credentials_line(raw_up, "TK Bí thư Cấp trên (3 cấp)")
        except Exception as exc:
            QMessageBox.warning(self, "Sai định dạng TK Bí thư Cấp trên", str(exc))
            return False
        return True

    # ------------------------------------------------------------------
    # Table Headers, Search/Filter, Context Menu (BOTH Mode 1 & Mode 2/3!)
    # ------------------------------------------------------------------
    def _configure_queue_table_headers(self) -> None:
        self.table.setColumnCount(11)
        self.table.setHorizontalHeaderLabels([
            "STT", "Thư mục", "Mã đơn vị", "Tên đơn vị (Excel C3)", "File Excel",
            "Kỳ Excel", "Bước hiện tại", "Trạng thái", "Số biên nhận", "Trạng thái đóng gói", "Lỗi / Ghi chú",
        ])
        for i, w in enumerate((40, 108, 142, 175, 155, 106, 155, 92, 92, 138)):
            self.table.setColumnWidth(i, w)

    def _configure_account_table_headers(self) -> None:
        self.table.setColumnCount(12)
        self.table.setHorizontalHeaderLabels([
            "STT", "Hàng", "Xã, phường", "Đơn vị", "Mã hồ sơ", "TK nhập liệu",
            "MK nhập liệu", "TT Đổi MK ĐV", "TK bí thư", "MK bí thư", "TT Đổi MK BT", "TT Web / Ghi chú",
        ])
        for i, w in enumerate((40, 46, 118, 170, 136, 146, 90, 102, 128, 90, 102)):
            self.table.setColumnWidth(i, w)

    def _apply_table_filter(self) -> None:
        query = (self.ed_table_search.text() or "").strip().lower()
        status_idx = self.cmb_status_filter.currentIndex()
        is_acc = self._current_mode == AppMode.ACCOUNT_SETUP

        for r in range(self.table.rowCount()):
            row_texts = [
                self.table.item(r, c).text().lower()
                for c in range(self.table.columnCount())
                if self.table.item(r, c) is not None
            ]
            joined = " ".join(row_texts)
            ok_query = (not query) or (query in joined)
            ok_status = True
            if status_idx > 0:
                if is_acc:
                    st_txt = " ".join(
                        (self.table.item(r, col).text().lower() if self.table.item(r, col) else "")
                        for col in (7, 10, 11)
                    )
                    if status_idx == 1:
                        ok_status = "chờ" in st_txt and "success" not in st_txt
                    elif status_idx == 2:
                        ok_status = "running" in st_txt or "đang" in st_txt
                    elif status_idx == 3:
                        ok_status = "success" in st_txt or "skipped_no_force" in st_txt
                    elif status_idx == 4:
                        ok_status = any(k in st_txt for k in ("fail", "error", "exhaust", "not_found", "ambiguous", "lỗi"))
                else:
                    st_cell = self.table.item(r, 7).text().lower() if self.table.item(r, 7) else ""
                    if status_idx == 1:
                        ok_status = "chờ" in st_cell
                    elif status_idx == 2:
                        ok_status = "đang" in st_cell
                    elif status_idx == 3:
                        ok_status = "hoàn thành" in st_cell
                    elif status_idx == 4:
                        ok_status = "lỗi" in st_cell or "dừng" in st_cell

            self.table.setRowHidden(r, not (ok_query and ok_status))

    def _on_table_context_menu(self, pos) -> None:
        idx = self.table.indexAt(pos)
        if not idx.isValid():
            return
        if not self.table.selectionModel().isRowSelected(idx.row()):
            self.table.selectRow(idx.row())

        menu = QMenu(self)
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            act_run = QAction("▷ Chạy dòng đang chọn (kể cả dòng đã SUCCESS)...", self)
            act_run.setEnabled((not self._is_busy) and self.table.rowCount() > 0)
            act_run.triggered.connect(self._on_mode1_run_selected)

            act_rm = QAction("✕ Bỏ dòng đang chọn khỏi lượt chạy này", self)
            act_rm.setEnabled((not self._is_busy) and self.table.rowCount() > 0)
            act_rm.triggered.connect(self._on_mode1_remove_selected)

            menu.addAction(act_run)
            menu.addAction(act_rm)
            if self._m1_excluded_rows:
                menu.addSeparator()
                act_restore = QAction(f"↻ Hiện lại tất cả ({len(self._m1_excluded_rows)} dòng đã bỏ)", self)
                act_restore.setEnabled(not self._is_busy)
                act_restore.triggered.connect(self._on_preview_account_excel)
                menu.addAction(act_restore)
            menu.exec(self.table.viewport().mapToGlobal(pos))
            return

        # Mode 2 & 3 context menu
        act_run = QAction("▷ Chạy đơn vị đang chọn...", self)
        act_run.setEnabled((not self._is_busy) and len(self._validated_units) > 0)
        act_run.triggered.connect(self._on_run_selected)

        act_edit_manual = QAction("✏ Sửa TK/MK thủ công cho đơn vị này...", self)
        act_edit_manual.setEnabled(not self._is_busy)
        act_edit_manual.triggered.connect(lambda: self._on_edit_row_manually(idx.row()))

        act_open = QAction("📂 Mở thư mục đơn vị", self)
        act_open.triggered.connect(lambda: self._open_row_unit_folder(idx.row()))

        act_del = QAction("✕ Bỏ khỏi hàng đợi", self)
        act_del.setEnabled(not self._is_busy)
        act_del.triggered.connect(self._on_remove_selected)

        menu.addAction(act_run)
        if self._current_mode == AppMode.DATA_ENTRY:
            menu.addAction(act_edit_manual)
        menu.addAction(act_open)
        menu.addSeparator()
        menu.addAction(act_del)
        menu.exec(self.table.viewport().mapToGlobal(pos))

    def _on_table_double_clicked(self, row: int, _col: int) -> None:
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            note_it = self.table.item(row, 11)
            if note_it and note_it.text().strip():
                QMessageBox.information(self, "Chi tiết ghi chú", note_it.text().strip())
            return
        err_item = self.table.item(row, 10)
        err_txt = err_item.text().strip() if err_item else ""
        fn_item = self.table.item(row, 1)
        fn = fn_item.text().strip() if fn_item else ""
        if err_txt:
            QMessageBox.information(self, f"Chi tiết ghi chú / lỗi — {fn}", err_txt)
        else:
            self._open_row_unit_folder(row)

    def _open_row_unit_folder(self, row: int) -> None:
        fn_item = self.table.item(row, 1)
        fn = fn_item.text().strip() if fn_item else ""
        if not fn:
            return
        base_str = self._validated_data_root or self._active_queue_data_dir()
        folder = resolve_data_root(base_str) / fn
        if folder.exists():
            os.startfile(str(folder))

    # ------------------------------------------------------------------
    # MODE 1: Account Excel Preview, Run All, Run Selected (even SUCCESS!), Remove Selected
    # ------------------------------------------------------------------
    def _require_valid_account_excel(self) -> Optional[str]:
        p = self.ed_acc_excel.text().strip()
        if not p or not Path(p).exists():
            QMessageBox.warning(
                self,
                "Chưa chọn file Excel tài khoản",
                "Vui lòng chọn file Excel tài khoản (.xlsx) hoặc bấm '+ Tạo mẫu' trước.",
            )
            return None
        return p

    def _update_mode1_selection_buttons(self) -> None:
        has_rows = self.table.rowCount() > 0 and self._current_mode == AppMode.ACCOUNT_SETUP
        self.btn_m1_run_sel.setEnabled((not self._is_busy) and has_rows)
        self.btn_m1_remove_sel.setEnabled((not self._is_busy) and has_rows)

    def _on_preview_account_excel(self) -> None:
        if not self._require_valid_account_excel():
            return
        self._m1_excluded_rows.clear()
        self._refresh_m1_flags_badge()
        self._collect_config()
        self._reload_account_excel_table()

    def _reload_account_excel_table(self) -> None:
        if self._current_mode != AppMode.ACCOUNT_SETUP or self._active_nav_key == "RAW":
            return
        excel_path = self.ed_acc_excel.text().strip()
        if not excel_path or not Path(excel_path).exists():
            self._m1_loaded_rows = []
            self._update_mode1_selection_buttons()
            return
        try:
            store = AccountExcelStore(excel_path, create_backup=False)
            sheet_name, rows = store.load_rows()
        except Exception as exc:
            self.lbl_stats.setText(f"Lỗi đọc file Excel tài khoản: {exc}")
            return

        fw = self.ed_filter_ward.text().strip()
        if fw:
            rows = [r for r in rows if store._ward_filter_matches(r.ward, fw)]
        if self._m1_excluded_rows:
            rows = [r for r in rows if r.row_index not in self._m1_excluded_rows]

        self._m1_loaded_rows = rows
        self._configure_account_table_headers()
        self.table.setRowCount(len(rows))
        kk_done = 0
        bt_done = 0
        err_cnt = 0

        for idx, r in enumerate(rows):
            bg: Optional[QColor] = None
            kk_ok = r.bot_status in (AccountProcessStatus.SUCCESS.value, AccountProcessStatus.SKIPPED_NO_FORCE_CHANGE.value)
            bt_ok = r.bt_bot_status in (AccountProcessStatus.SUCCESS.value, AccountProcessStatus.SKIPPED_NO_FORCE_CHANGE.value)
            if kk_ok:
                kk_done += 1
            if bt_ok:
                bt_done += 1
            has_err = any(
                "FAILED" in st or "ERROR" in st or "EXHAUSTED" in st or "NOT_FOUND" in st or "AMBIGUOUS" in st
                for st in (r.bot_status, r.bt_bot_status, r.web_status)
            )
            if has_err:
                err_cnt += 1
                bg = QColor("#FDECEC")
            elif kk_ok and bt_ok:
                bg = QColor("#E6F7EC")
            elif r.kekhai_password or r.pheduyet_password:
                bg = QColor("#FEF9E2")

            note_parts = [x for x in (r.web_status, r.bot_error_note, r.bt_bot_error_note, r.web_note) if x]
            vals = [
                str(idx + 1),
                str(r.row_index),
                r.ward,
                r.unit_name,
                r.doc_code,
                r.kekhai_username,
                _mask_pwd_cell(r.effective_kekhai_password),
                r.bot_status or "Chờ",
                r.pheduyet_username,
                _mask_pwd_cell(r.effective_pheduyet_password),
                r.bt_bot_status or "Chờ",
                " | ".join(note_parts[:2]),
            ]
            self._fill_row(idx, vals, bg)

        total = len(rows)
        self.progress.setValue(int((kk_done / max(1, total)) * 100) if total else 0)
        excl_txt = f" | Đã bỏ tạm: {len(self._m1_excluded_rows)}" if self._m1_excluded_rows else ""
        self.lbl_stats.setText(
            f"Sheet '{sheet_name}' | Tổng: {total} | ĐV xong: {kk_done}/{total} | "
            f"BT xong: {bt_done}/{total} | Lỗi: {err_cnt}{excl_txt}"
        )
        self._apply_table_filter()
        self._update_mode1_selection_buttons()
        self._refresh_m1_flags_badge()

    def _get_selected_mode1_rows(self) -> List[AccountRow]:
        sel_visual = sorted({idx.row() for idx in self.table.selectionModel().selectedRows()})
        by_row_index = {r.row_index: r for r in self._m1_loaded_rows}
        picked: List[AccountRow] = []
        for vr in sel_visual:
            it = self.table.item(vr, 1)  # Col 1 = Excel row_index ("Hàng")
            if it is None:
                continue
            try:
                ex_row = int(it.text().strip())
            except ValueError:
                continue
            acc_row = by_row_index.get(ex_row)
            if acc_row is not None:
                picked.append(acc_row)
        return picked

    def _on_mode1_run_selected(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        picked = self._get_selected_mode1_rows()
        if not picked:
            QMessageBox.information(
                self,
                "Chưa chọn dòng",
                "Hãy chọn 1 hoặc nhiều dòng trên bảng (giữ Ctrl hoặc Shift để chọn nhiều) trước khi bấm '▷ Chạy dòng chọn'.",
            )
            return

        done_statuses = {AccountProcessStatus.SUCCESS.value, AccountProcessStatus.SKIPPED_NO_FORCE_CHANGE.value}
        has_done = any((r.bot_status in done_statuses) or (r.bt_bot_status in done_statuses) for r in picked)
        summaries = [f"Hàng {r.row_index}: {r.doc_code or r.unit_name or r.kekhai_username}" for r in picked]

        dlg = Mode1RunSelectedDialog(summaries, has_completed_rows=has_done, parent=self)
        if not dlg.exec():
            return
        action, scope, skip_temp = dlg.selected_choice()
        sel_indices = [r.row_index for r in picked]

        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._account_engine = AccountWorkflowEngine(
            config=cfg,
            logger=logger,
            masker=get_secret_masker(),
            on_excel_updated=self.bridge.account_table_refresh_signal.emit,
            on_status=self.bridge.status_label_signal.emit,
        )
        self._set_controls_running(True)

        if action == "RESOLVE":
            self.lbl_stats.setText(f"Đang Tự dò TK (F/K) lại cho {len(sel_indices)} dòng chọn...")

            def _worker_resolve():
                try:
                    res = self._account_engine.run_resolve_accounts(
                        excel_path=excel_path,
                        use_secretary=True,
                        overwrite=True,
                        dry_run=cfg.dry_run_accounts,
                        selected_row_indices=sel_indices,
                    )
                    self.bridge.account_op_done_signal.emit(
                        True, f"Hoàn tất Tự dò TK cho {len(res)} dòng chọn."
                    )
                except Exception as exc:
                    logger.error("Lỗi Tự dò TK dòng chọn: %s", exc)
                    self.bridge.account_op_done_signal.emit(False, str(exc))

            self._worker_thread = threading.Thread(target=_worker_resolve, daemon=True)
            self._worker_thread.start()
            return

        self.lbl_stats.setText(f"Đang chạy lại {len(sel_indices)} dòng chọn (phạm vi={scope})...")

        def _worker_setup():
            try:
                summary: AccountSetupSummary = self._account_engine.run_account_setup(
                    excel_path=excel_path,
                    use_secretary=True,
                    retry_failed=False,
                    dry_run=cfg.dry_run_accounts,
                    must_change_reset=True,
                    selected_row_indices=sel_indices,
                    force_rerun_completed=True,
                    account_scope=scope,
                    skip_temp_pwd=skip_temp,
                    reset_before_run=True,
                )
                if summary.stopped_early and summary.error_message:
                    self.bridge.account_op_done_signal.emit(False, f"{summary.error_message}\n\n{summary.summary_text}")
                else:
                    self.bridge.account_op_done_signal.emit(
                        True, f"Hoàn tất chạy lại {len(sel_indices)} dòng chọn!\n{summary.summary_text}"
                    )
            except Exception as exc:
                logger.exception("Lỗi chạy dòng chọn Chế độ 1: %s", exc)
                self.bridge.account_op_done_signal.emit(False, str(exc))

        self._worker_thread = threading.Thread(target=_worker_setup, daemon=True)
        self._worker_thread.start()

    def _on_mode1_remove_selected(self) -> None:
        if self._is_busy:
            return
        picked = self._get_selected_mode1_rows()
        if not picked:
            QMessageBox.information(
                self, "Chưa chọn dòng", "Hãy chọn 1 hoặc nhiều dòng trên bảng trước khi bấm '✕ Bỏ dòng chọn'."
            )
            return
        preview = ", ".join(f"Hàng {r.row_index} ({r.doc_code or r.unit_name})" for r in picked[:5])
        if len(picked) > 5:
            preview += f" ... (+{len(picked) - 5})"
        ans = QMessageBox.question(
            self,
            "Bỏ dòng khỏi lượt chạy này",
            f"Bỏ tạm {len(picked)} dòng đang chọn khỏi bảng và lượt chạy Chế độ 1?\n({preview})\n\n"
            f"• File Excel gốc KHÔNG bị xóa dòng.\n"
            f"• Bấm '① Xem trước Excel' bất cứ lúc nào để hiện lại đầy đủ tất cả các dòng.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return
        for r in picked:
            self._m1_excluded_rows.add(r.row_index)
        self._reload_account_excel_table()
        self.bridge.log_signal.emit(
            "INFO", f"[Chế độ 1] Đã bỏ tạm {len(picked)} dòng khỏi lượt chạy hiện tại ({preview})."
        )

    def _on_run_mode1_account_setup(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._account_engine = AccountWorkflowEngine(
            config=cfg,
            logger=logger,
            masker=get_secret_masker(),
            on_excel_updated=self.bridge.account_table_refresh_signal.emit,
            on_status=self.bridge.status_label_signal.emit,
        )
        self._set_controls_running(True)
        excl = set(self._m1_excluded_rows) if self._m1_excluded_rows else None
        self.lbl_stats.setText("Đang chạy Chế độ 1: Lấy MK tạm & Đổi mật khẩu (Bí thư Web + Nhập liệu App)...")

        def _worker():
            try:
                summary: AccountSetupSummary = self._account_engine.run_account_setup(
                    excel_path=excel_path,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    retry_failed=cfg.retry_failed_accounts,
                    dry_run=cfg.dry_run_accounts,
                    must_change_reset=cfg.must_change_reset,
                    excluded_row_indices=excl,
                )
                if summary.stopped_early and summary.error_message:
                    self.bridge.account_op_done_signal.emit(False, f"{summary.error_message}\n\n{summary.summary_text}")
                else:
                    self.bridge.account_op_done_signal.emit(True, f"Hoàn tất Lấy & Đổi TK/MK!\n{summary.summary_text}")
            except Exception as exc:
                logger.exception("Lỗi Chế độ 1: %s", exc)
                self.bridge.account_op_done_signal.emit(False, str(exc))

        self._worker_thread = threading.Thread(target=_worker, daemon=True)
        self._worker_thread.start()

    def _on_run_resolve_accounts(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._account_engine = AccountWorkflowEngine(
            config=cfg,
            logger=logger,
            masker=get_secret_masker(),
            on_excel_updated=self.bridge.account_table_refresh_signal.emit,
            on_status=self.bridge.status_label_signal.emit,
        )
        self._set_controls_running(True)
        excl = set(self._m1_excluded_rows) if self._m1_excluded_rows else None
        self.lbl_stats.setText("Đang tự dò tên tài khoản (F / K) từ /nguoi-dung...")

        def _worker():
            try:
                res = self._account_engine.run_resolve_accounts(
                    excel_path=excel_path,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    dry_run=cfg.dry_run_accounts,
                    excluded_row_indices=excl,
                )
                self.bridge.account_op_done_signal.emit(True, f"Hoàn tất Tự dò TK (F/K): đã xử lý {len(res)} dòng.")
            except EmergencyStopError as exc:
                logger.warning(str(exc))
                self.bridge.account_op_done_signal.emit(False, str(exc))
            except Exception as exc:
                logger.error("Lỗi Tự dò TK: %s", exc)
                self.bridge.account_op_done_signal.emit(False, str(exc))

        self._worker_thread = threading.Thread(target=_worker, daemon=True)
        self._worker_thread.start()

    def _on_run_fetch_org_codes(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._account_engine = AccountWorkflowEngine(
            config=cfg,
            logger=logger,
            masker=get_secret_masker(),
            on_excel_updated=self.bridge.account_table_refresh_signal.emit,
            on_status=self.bridge.status_label_signal.emit,
        )
        self._set_controls_running(True)
        excl = set(self._m1_excluded_rows) if self._m1_excluded_rows else None
        self.lbl_stats.setText("Đang tra cứu Mã cơ quan từ Cây tổ chức (/to-chuc)...")

        def _worker():
            try:
                counts = self._account_engine.run_fetch_org_codes(
                    excel_path=excel_path,
                    filter_ward=cfg.filter_ward,
                    dry_run=cfg.dry_run_accounts,
                    excluded_row_indices=excl,
                )
                self.bridge.account_op_done_signal.emit(True, f"Hoàn tất Lấy Mã cơ quan (/to-chuc): {counts}")
            except EmergencyStopError as exc:
                logger.warning(str(exc))
                self.bridge.account_op_done_signal.emit(False, str(exc))
            except Exception as exc:
                logger.error("Lỗi Lấy Mã cơ quan: %s", exc)
                self.bridge.account_op_done_signal.emit(False, str(exc))

        self._worker_thread = threading.Thread(target=_worker, daemon=True)
        self._worker_thread.start()

    def _on_account_op_done(self, ok: bool, message: str) -> None:
        self._set_controls_running(False)
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            self._reload_account_excel_table()
        if ok:
            QMessageBox.information(self, "Hoàn tất", message)
        else:
            QMessageBox.warning(self, "Đã dừng / Có lỗi", message)

    # ------------------------------------------------------------------
    # MODE 2: '+ Thêm đơn vị thủ công' & Right-click Edit
    # ------------------------------------------------------------------
    def _on_edit_row_manually(self, row: int) -> None:
        fn_item = self.table.item(row, 1)
        code_item = self.table.item(row, 2)
        fn = fn_item.text().strip() if fn_item else ""
        code = code_item.text().strip() if code_item else ""
        prefill = next(
            (u for u in self._validated_units if u.unit_code == code or u.folder_name == fn),
            None,
        )
        self._on_manual_add_unit(prefill=prefill)

    def _on_manual_add_unit(self, prefill: Optional[UnitInput] = None) -> None:
        if self._is_busy:
            return
        cfg = self._collect_config()
        active_root = self._active_queue_data_dir(cfg)
        search_dirs = [
            d for d in (cfg.excel_source_dir, active_root, cfg.data_root_dir, cfg.excel_staging_dir)
            if d and d.strip()
        ]
        dlg = ManualUnitDialog(
            target_root_dir=active_root,
            hierarchy_levels=cfg.hierarchy_levels,
            default_upper_secretary=cfg.upper_secretary_line,
            auto_search_dirs=search_dirs,
            expected_period=cfg.period_label,
            account_excel_path=cfg.account_excel_path,
            prefill_unit=prefill,
            parent=self,
        )
        if not dlg.exec() or dlg.result_unit is None:
            return

        new_unit = dlg.result_unit
        self._init_managers(data_root_override=active_root)
        assert self._state_manager is not None

        # Replace existing unit with same code if already in queue, else append cleanly
        replaced = False
        for i, existing in enumerate(self._validated_units):
            if existing.unit_code.upper() == new_unit.unit_code.upper():
                self._validated_units[i] = new_unit
                replaced = True
                break
        if not replaced:
            self._validated_units.append(new_unit)

        self._validated_data_root = active_root
        self._excluded_folders.discard(new_unit.folder_name)
        self._preview_issues = [
            iss for iss in self._preview_issues if iss.folder_name != new_unit.folder_name
        ]

        # Refresh UnitState cleanly (keeps completed steps if not failed, or clears FAILED so user can retry!)
        st = self._state_manager.ensure_unit(new_unit)
        if st.overall_status == UnitStatus.FAILED.value:
            self._state_manager.update(
                new_unit.unit_code,
                overall_status=UnitStatus.PENDING.value,
                error_message="",
            )

        self._configure_queue_table_headers()
        self._render_preview_table(self._validated_units, self._preview_issues)
        self._update_queue_selection_buttons()

        sync_note = (
            f" (đã đồng bộ ngược {dlg.synced_excel_rows} dòng vào file Excel TK)"
            if dlg.synced_excel_rows > 0
            else ""
        )
        action_lbl = "Cập nhật" if replaced else "Thêm mới"
        self.bridge.log_signal.emit(
            "INFO",
            f"[Thêm thủ công] Đã {action_lbl} đơn vị {new_unit.unit_code} ({new_unit.excel_meta.unit_name}) "
            f"từ '{new_unit.excel_meta.file_name}' vào hàng đợi{sync_note}.",
        )
        QMessageBox.information(
            self,
            f"Đã {action_lbl} đơn vị vào hàng đợi",
            f"• Mã đơn vị: {new_unit.unit_code}\n"
            f"• Tên đơn vị: {new_unit.excel_meta.unit_name}\n"
            f"• File Excel: {new_unit.excel_meta.file_name} (10 biểu ĐẠT)\n"
            f"• Thư mục: {new_unit.folder_name}{sync_note}\n\n"
            f"Bạn có thể chọn dòng này và bấm '▷ Chạy chọn' hoặc bấm '▶ ② Bắt đầu / Tiếp tục' ngay!",
        )

    # ------------------------------------------------------------------
    # Unordered Excel Matcher & Mode 3 Full Pipeline
    # ------------------------------------------------------------------
    def _on_reconcile_and_materialize(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        src_dir = self.ed_excel_src_dir.text().strip()
        if not src_dir or not Path(src_dir).exists():
            QMessageBox.warning(
                self, "Chưa chọn thư mục Excel kê khai", "Vui lòng chọn thư mục chứa các file Excel kê khai trước."
            )
            return

        cfg = self._collect_config()
        if not self._validate_upper_secretary_if_3tier(cfg):
            return
        staging_dir = (cfg.excel_staging_dir or str(get_app_base_dir() / "DU_LIEU_GHEP")).strip()
        if self._validated_units and self._validated_data_root and self._validated_data_root != staging_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers(data_root_override=staging_dir)
        assert self._report_manager is not None and self._state_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._set_controls_running(True)
        self.lbl_stats.setText("Đang đối soát Mã hồ sơ và ghép file Excel kê khai vào thư mục tạm...")

        def _worker():
            try:
                report = reconcile_accounts_with_excels(
                    account_excel_path=excel_path,
                    excel_source_dir=src_dir,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    logger=logger,
                )
                batch_valid: List[UnitInput] = []
                batch_issues: list = []
                other_folders: set = set()
                if report.matched:
                    materialized = materialize_du_lieu(
                        report,
                        staging_dir,
                        logger=logger,
                        hierarchy_levels=cfg.hierarchy_levels,
                        upper_secretary_line=cfg.upper_secretary_line,
                    )
                    matched_names = {p.name for p in materialized}
                    all_valid, all_issues = validate_all_folders(
                        staging_dir,
                        expected_period=cfg.period_label,
                        hierarchy_levels=cfg.hierarchy_levels,
                    )
                    batch_valid = [u for u in all_valid if u.folder_name in matched_names]
                    batch_issues = [i for i in all_issues if i.folder_name in matched_names]
                    du_root = Path(staging_dir)
                    other_folders = {
                        p.name for p in du_root.iterdir()
                        if p.is_dir() and p.name not in matched_names
                    } if du_root.exists() else set()
                    for u in batch_valid:
                        self._state_manager.ensure_unit(u)

                report_xlsx = Path(cfg.report_root_dir) / "doi_soat_ghep_file.xlsx"
                export_match_report_xlsx(report, report_xlsx)
                self.bridge.match_done_signal.emit(report, str(report_xlsx), batch_valid, batch_issues, other_folders)
            except Exception as exc:
                logger.exception("Lỗi ghép đối soát Excel: %s", exc)
                self.bridge.match_done_signal.emit(None, str(exc), [], [], set())

        threading.Thread(target=_worker, daemon=True).start()

    def _on_match_done(
        self,
        report: Optional[MatchReport],
        info: str,
        batch_valid: List[UnitInput],
        batch_issues: list,
        other_folders: set,
    ) -> None:
        self._set_controls_running(False)
        if report is None:
            QMessageBox.critical(self, "Lỗi ghép đối soát Excel", info)
            return
        self._last_match_report = report

        details = [f"Tổng quan đối soát: {report.summary_text}", f"Báo cáo chi tiết: {info}"]
        if report.missing_excel:
            details.append(f"\n• Thiếu file Excel ({len(report.missing_excel)}): " + ", ".join(x.doc_code for x in report.missing_excel[:8]))
        if report.duplicate_excel:
            details.append(f"\n• Trùng ≥2 file 10 biểu ({len(report.duplicate_excel)}): " + ", ".join(x.doc_code for x in report.duplicate_excel[:8]))
        if report.missing_doc_code or report.missing_credentials:
            details.append(f"\n• Thiếu Mã hồ sơ ({len(report.missing_doc_code)}) / Thiếu TK-MK ({len(report.missing_credentials)})")
        if batch_issues:
            details.append(f"\n• Lỗi kiểm tra Excel ({len(batch_issues)}): " + "; ".join(f"[{i.folder_name}] {i.message}" for i in batch_issues[:4]))

        if self._current_mode in (AppMode.DATA_ENTRY, AppMode.FULL_PIPELINE) and report.matched:
            staging_dir = self.ed_data_dir_adv.text().strip() or str(get_app_base_dir() / "DU_LIEU_GHEP")
            self._validated_units = list(batch_valid or [])
            self._validated_data_root = staging_dir
            self._preview_issues = list(batch_issues or [])
            self._excluded_folders = set(other_folders or set())
            self._configure_queue_table_headers()
            self._render_preview_table(self._validated_units, self._preview_issues)
            self._update_queue_selection_buttons()

        QMessageBox.information(self, "Kết quả ghép & đối soát Excel", "\n".join(details))

    def _on_mode3_batch_ready(self, batch_units: List[UnitInput], staging_dir: str, other_folders: set) -> None:
        self._validated_units = list(batch_units or [])
        self._validated_data_root = staging_dir
        self._excluded_folders = set(other_folders or set())
        self._refresh_table_from_state()

    def _on_run_mode3_full_pipeline(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        src_dir = self.ed_excel_src_dir.text().strip()
        if not src_dir or not Path(src_dir).exists():
            QMessageBox.warning(
                self, "Thiếu thư mục Excel kê khai", "Chế độ Toàn trình cần chọn cả Excel TK và Thư mục file kê khai."
            )
            return

        cfg = self._collect_config()
        if not self._validate_upper_secretary_if_3tier(cfg):
            return
        staging_dir = (cfg.excel_staging_dir or str(get_app_base_dir() / "DU_LIEU_GHEP")).strip()
        if self._validated_units and self._validated_data_root and self._validated_data_root != staging_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers(data_root_override=staging_dir)
        assert self._report_manager and self._state_manager and self._queue_manager
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        if self._engine is not None:
            try:
                self._engine.web_driver.close()
            except Exception:
                pass

        self._engine = WorkflowEngine(
            config=cfg,
            state_manager=self._state_manager,
            report_manager=self._report_manager,
            queue_manager=self._queue_manager,
            logger=logger,
            on_state_changed=self.bridge.state_signal.emit,
            on_queue_changed=self.bridge.queue_signal.emit,
            on_engine_stopped=None,
        )
        self._account_engine = AccountWorkflowEngine(
            config=cfg,
            logger=logger,
            desktop_driver=self._engine.desktop_driver,
            masker=get_secret_masker(),
            on_status=self.bridge.status_label_signal.emit,
        )

        self._set_controls_running(True)
        self.lbl_stats.setText("Chế độ Toàn trình: Đang chạy Pha 1–2 (Lấy & Đổi TK/MK)...")

        def _full_worker():
            try:
                acc_summary = self._account_engine.run_account_setup(
                    excel_path=excel_path,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    retry_failed=cfg.retry_failed_accounts,
                    dry_run=cfg.dry_run_accounts,
                    must_change_reset=cfg.must_change_reset,
                )
                if acc_summary.stopped_early:
                    self.bridge.finished_signal.emit(
                        False, f"Toàn trình dừng ở Pha 1–2: {acc_summary.error_message}\n{acc_summary.summary_text}"
                    )
                    return

                if cfg.dry_run_accounts:
                    self.bridge.finished_signal.emit(
                        True, f"[DRY-RUN] Chạy thử xong Pha 1–2.\n{acc_summary.summary_text}"
                    )
                    return

                self.bridge.status_label_signal.emit("Toàn trình: Đang đối soát & ghép file Excel kê khai...")
                report = reconcile_accounts_with_excels(
                    account_excel_path=excel_path,
                    excel_source_dir=src_dir,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    logger=logger,
                )
                report_xlsx = Path(cfg.report_root_dir) / "doi_soat_ghep_file.xlsx"
                export_match_report_xlsx(report, report_xlsx)

                if not report.matched:
                    self.bridge.finished_signal.emit(
                        False,
                        f"Pha 1–2 xong ({acc_summary.summary_text}), nhưng KHÔNG có đơn vị nào khớp file Excel!\n"
                        f"{report.summary_text}\nXem báo cáo: {report_xlsx}",
                    )
                    return

                materialized_folders = materialize_du_lieu(
                    report,
                    staging_dir,
                    logger=logger,
                    hierarchy_levels=cfg.hierarchy_levels,
                    upper_secretary_line=cfg.upper_secretary_line,
                )
                matched_folder_names = {p.name for p in materialized_folders}

                self.bridge.status_label_signal.emit(
                    f"Toàn trình — Pha 3: Đang chạy Nhập liệu cho {len(materialized_folders)} đơn vị..."
                )
                all_valid, val_issues = validate_all_folders(
                    staging_dir, expected_period=cfg.period_label, hierarchy_levels=cfg.hierarchy_levels
                )
                batch_units = [u for u in all_valid if u.folder_name in matched_folder_names]
                batch_issues = [i for i in val_issues if i.folder_name in matched_folder_names]
                if not batch_units:
                    issue_txt = "; ".join(f"[{i.folder_name}] {i.message}" for i in batch_issues[:5])
                    self.bridge.finished_signal.emit(False, f"Thư mục ghép ra chưa đạt kiểm tra: {issue_txt}")
                    return

                du_root = Path(staging_dir)
                other_folders = {
                    p.name for p in du_root.iterdir() if p.is_dir() and p.name not in matched_folder_names
                } if du_root.exists() else set()

                for u in batch_units:
                    self._state_manager.ensure_unit(u)
                self.bridge.mode3_batch_ready_signal.emit(batch_units, staging_dir, other_folders)

                ok_p3 = self._engine.run_all(
                    prevalidated_units=batch_units,
                    auto_watch_new_folders=False,
                    excluded_folders=other_folders,
                )
                summary_msg = (
                    f"Hoàn tất Toàn trình!\n"
                    f"- Pha 1–2: {acc_summary.summary_text}\n"
                    f"- Đối soát: {report.summary_text}\n"
                    f"- Pha 3 (Nhập liệu): {'Thành công' if ok_p3 else 'Có đơn vị lỗi — xem BAO_CAO\\ket_qua.xlsx'}"
                )
                self.bridge.finished_signal.emit(ok_p3, summary_msg)
            except EmergencyStopError as exc:
                self.bridge.finished_signal.emit(False, str(exc))
            except Exception as exc:
                logger.exception("Lỗi Chế độ Toàn trình: %s", exc)
                self.bridge.finished_signal.emit(False, f"Lỗi Chế độ Toàn trình: {exc}")

        self._worker_thread = threading.Thread(target=_full_worker, daemon=True)
        self._worker_thread.start()

    # ------------------------------------------------------------------
    # MODE 2: Queue Preview, Start, Run Selected, Remove Selected, Rescan
    # ------------------------------------------------------------------
    def _on_preview_queue(self) -> None:
        if self._current_mode == AppMode.DATA_ENTRY and self._data_entry_source == "EXCEL":
            self._on_preview_queue_from_excel()
            return

        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers()
        assert self._report_manager is not None and self._state_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._excluded_folders.clear()
        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_stats.setText("Đang quét và kiểm tra toàn bộ thư mục DU_LIEU...")

        def _worker():
            try:
                valid_units, issues = validate_all_folders(
                    cfg.data_root_dir,
                    expected_period=cfg.period_label,
                    hierarchy_levels=cfg.hierarchy_levels,
                )
                for u in valid_units:
                    self._state_manager.ensure_unit(u)
                self.bridge.preview_done_signal.emit(valid_units, issues)
            except Exception as exc:
                logger.error(f"Lỗi khi kiểm tra hàng đợi: {exc}")
                self.bridge.preview_done_signal.emit([], [])

        threading.Thread(target=_worker, daemon=True).start()

    def _on_preview_queue_from_excel(self) -> None:
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        src_dir = self.ed_excel_src_dir.text().strip()
        if not src_dir or not Path(src_dir).exists():
            QMessageBox.warning(
                self, "Chưa chọn thư mục Excel kê khai", "Vui lòng chọn thư mục chứa các file Excel kê khai."
            )
            return

        cfg = self._collect_config()
        if not self._validate_upper_secretary_if_3tier(cfg):
            return

        staging_dir = (cfg.excel_staging_dir or str(get_app_base_dir() / "DU_LIEU_GHEP")).strip()
        self._init_managers(data_root_override=staging_dir)
        assert self._report_manager is not None and self._state_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._excluded_folders.clear()
        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_stats.setText("Đang đối soát Excel TK/MK với thư mục kê khai & ghép hàng đợi...")

        def _worker():
            try:
                report = reconcile_accounts_with_excels(
                    account_excel_path=excel_path,
                    excel_source_dir=src_dir,
                    use_secretary=True,
                    filter_ward=cfg.filter_ward,
                    logger=logger,
                )
                report_xlsx = Path(cfg.report_root_dir) / "doi_soat_ghep_file.xlsx"
                export_match_report_xlsx(report, report_xlsx)
                if not report.matched:
                    self.bridge.preview_excel_done_signal.emit([], [], report, str(report_xlsx), "", set())
                    return

                materialized = materialize_du_lieu(
                    report,
                    staging_dir,
                    logger=logger,
                    hierarchy_levels=cfg.hierarchy_levels,
                    upper_secretary_line=cfg.upper_secretary_line,
                )
                matched_names = {p.name for p in materialized}
                all_valid, all_issues = validate_all_folders(
                    staging_dir, expected_period=cfg.period_label, hierarchy_levels=cfg.hierarchy_levels
                )
                batch_valid = [u for u in all_valid if u.folder_name in matched_names]
                batch_issues = [i for i in all_issues if i.folder_name in matched_names]
                du_root = Path(staging_dir)
                other_folders = {
                    p.name for p in du_root.iterdir() if p.is_dir() and p.name not in matched_names
                } if du_root.exists() else set()
                for u in batch_valid:
                    self._state_manager.ensure_unit(u)

                self.bridge.preview_excel_done_signal.emit(
                    batch_valid, batch_issues, report, str(report_xlsx), "", other_folders
                )
            except Exception as exc:
                logger.exception("Lỗi ghép & kiểm tra từ Excel: %s", exc)
                self.bridge.preview_excel_done_signal.emit([], [], None, "", str(exc), set())

        threading.Thread(target=_worker, daemon=True).start()

    def _on_preview_excel_done(
        self,
        valid_units: List[UnitInput],
        issues: list,
        report: Optional[MatchReport],
        report_xlsx: str,
        err: str,
        excluded_others: set,
    ) -> None:
        self._set_controls_running(False)
        if err or report is None:
            self.lbl_stats.setText("Ghép & kiểm tra từ Excel thất bại.")
            QMessageBox.critical(self, "Lỗi ghép & kiểm tra từ Excel", err or "Không thể đọc/ghép file Excel.")
            return

        self._last_match_report = report
        self._validated_units = valid_units
        self._validated_data_root = self.ed_data_dir_adv.text().strip() or str(get_app_base_dir() / "DU_LIEU_GHEP")
        self._preview_issues = issues
        self._excluded_folders = set(excluded_others or set())

        if self._current_mode != AppMode.ACCOUNT_SETUP:
            self._configure_queue_table_headers()
            self._render_preview_table(valid_units, issues)
        self._update_queue_selection_buttons()

        if not report.matched:
            self.btn_start.setEnabled(False)
            QMessageBox.warning(
                self,
                "Chưa có đơn vị nào khớp để nhập liệu",
                f"Tổng quan: {report.summary_text}\nBáo cáo: {report_xlsx}",
            )
            return

        unmatched_notes = []
        if report.missing_excel:
            unmatched_notes.append(f"• Thiếu file Excel ({len(report.missing_excel)}): " + ", ".join(x.doc_code for x in report.missing_excel[:8]))
        if report.duplicate_excel:
            unmatched_notes.append(f"• Trùng ≥2 file 10 biểu ({len(report.duplicate_excel)}): " + ", ".join(x.doc_code for x in report.duplicate_excel[:8]))
        if report.missing_doc_code or report.missing_credentials:
            unmatched_notes.append(f"• Thiếu Mã hồ sơ ({len(report.missing_doc_code)}) / Thiếu TK-MK ({len(report.missing_credentials)})")
        if issues:
            unmatched_notes.append(f"• Lỗi kiểm tra Excel ({len(issues)}): " + "; ".join(f"[{i.folder_name}] {i.message}" for i in issues[:4]))

        if unmatched_notes:
            can_run = len(valid_units) > 0 and (not issues or self.chk_continue_on_error.isChecked())
            self.btn_start.setEnabled(can_run)
            QMessageBox.warning(
                self,
                f"Đã ghép {len(valid_units)} đơn vị hợp lệ (có mục cảnh báo)",
                f"Tổng quan: {report.summary_text}\nHợp lệ sẵn sàng: {len(valid_units)}\nBáo cáo: {report_xlsx}\n\n"
                + "\n".join(unmatched_notes),
            )
            return

        self.btn_start.setEnabled(len(valid_units) > 0)
        self.bridge.log_signal.emit("INFO", f"[Chế độ 2 · Excel] Ghép & kiểm tra ĐẠT 100%: {len(valid_units)} đơn vị sẵn sàng!")

    def _on_preview_done(self, valid_units: List[UnitInput], issues: list) -> None:
        self._set_controls_running(False)
        self._validated_units = valid_units
        self._validated_data_root = self.ed_data_dir.text().strip()
        self._preview_issues = issues
        if self._current_mode != AppMode.ACCOUNT_SETUP:
            self._configure_queue_table_headers()
            self._render_preview_table(valid_units, issues)
        self._update_queue_selection_buttons()

        if issues:
            assert self._report_manager is not None
            self._report_manager.save_error_detail(
                unit_code="PREFLIGHT",
                step="PREFLIGHT_VALIDATION",
                error_message=f"Có {len(issues)} thư mục lỗi đầu vào.",
                detail={"issues": [i.__dict__ for i in issues]},
            )
            detail_lines = "\n".join(f"- [{i.folder_name}] {i.message}" for i in issues[:12])
            if self.chk_continue_on_error.isChecked() and len(valid_units) > 0:
                self.btn_start.setEnabled(True)
                QMessageBox.warning(
                    self,
                    "Có thư mục lỗi đầu vào — Vẫn có thể chạy đơn vị hợp lệ",
                    f"Phát hiện {len(issues)} thư mục lỗi và {len(valid_units)} đơn vị hợp lệ:\n\n{detail_lines}",
                )
            else:
                self.btn_start.setEnabled(False)
                QMessageBox.critical(
                    self,
                    "Lỗi kiểm tra đầu vào",
                    f"Phát hiện {len(issues)} lỗi trong DU_LIEU:\n\n{detail_lines}",
                )
            return

        self.btn_start.setEnabled(len(valid_units) > 0)
        if valid_units:
            self.bridge.log_signal.emit("INFO", f"Kiểm tra đầu vào ĐẠT 100%: {len(valid_units)} đơn vị hợp lệ sẵn sàng.")

    def _update_queue_selection_buttons(self) -> None:
        has_valid = len(self._validated_units) > 0
        has_any = (len(self._validated_units) + len(self._preview_issues)) > 0 or self.table.rowCount() > 0
        self.btn_start.setEnabled((not self._is_busy) and has_valid)
        self.btn_run_selected.setEnabled((not self._is_busy) and has_valid)
        self.btn_remove_selected.setEnabled((not self._is_busy) and has_any)
        self.btn_m3_run_sel.setEnabled((not self._is_busy) and has_valid)
        self.btn_m3_remove.setEnabled((not self._is_busy) and has_any)

    def _render_preview_table(self, valid_units: List[UnitInput], issues: list) -> None:
        assert self._state_manager is not None
        total_rows = len(valid_units) + len(issues)
        self.table.setRowCount(total_rows)

        row_idx = 0
        completed_cnt = 0
        failed_cnt = 0

        for iss in issues:
            vals = [str(row_idx + 1), iss.folder_name, "(Lỗi đầu vào)", "", "", "", "Kiểm tra đầu vào", "LỖI — DỪNG", "", "", iss.message]
            self._fill_row(row_idx, vals, QColor("#FDECEC"))
            row_idx += 1
            failed_cnt += 1

        for u in valid_units:
            st = self._state_manager.get(u.unit_code)
            step_lbl = ""
            status_lbl = "Chờ xử lý"
            receipt = ""
            pkg = ""
            err = ""
            bg = None
            if st:
                try:
                    step_lbl = STEP_DISPLAY_NAMES.get(WorkflowStep(st.current_step), st.current_step)
                except Exception:
                    step_lbl = st.current_step
                status_lbl = STATUS_VN.get(st.overall_status, st.overall_status)
                receipt = st.receipt_number
                pkg = st.status_package
                err = st.error_message
                if st.overall_status == UnitStatus.COMPLETED.value:
                    completed_cnt += 1
                    bg = QColor("#E6F7EC")
                elif st.overall_status == UnitStatus.FAILED.value:
                    failed_cnt += 1
                    bg = QColor("#FDECEC")
                elif st.overall_status == UnitStatus.IN_PROGRESS.value:
                    bg = QColor("#FEF9E2")

            vals = [
                str(row_idx + 1), u.folder_name, u.unit_code, u.excel_meta.unit_name,
                u.excel_meta.file_name, u.excel_meta.period_text, step_lbl, status_lbl, receipt, pkg, err,
            ]
            self._fill_row(row_idx, vals, bg)
            row_idx += 1

        pct = int((completed_cnt / max(1, len(valid_units))) * 100) if valid_units else 0
        self.progress.setValue(pct)
        self.lbl_stats.setText(
            f"Hợp lệ: {len(valid_units)} | Hoàn thành: {completed_cnt} | Còn lại: {len(valid_units) - completed_cnt} | Lỗi: {failed_cnt}"
        )
        self._apply_table_filter()

    def _fill_row(self, row_idx: int, values: List[str], bg: Optional[QColor] = None) -> None:
        for col, text in enumerate(values):
            item = QTableWidgetItem(text)
            if bg is not None:
                item.setBackground(bg)
            self.table.setItem(row_idx, col, item)

    def _refresh_table_from_state(self) -> None:
        if not self._state_manager or self._current_mode == AppMode.ACCOUNT_SETUP:
            return
        self._configure_queue_table_headers()
        states = self._state_manager.all_states()
        self.table.setRowCount(len(states))
        completed_cnt = 0
        failed_cnt = 0
        in_prog_cnt = 0

        for idx, st in enumerate(states):
            try:
                step_lbl = STEP_DISPLAY_NAMES.get(WorkflowStep(st.current_step), st.current_step)
            except Exception:
                step_lbl = st.current_step
            bg = None
            if st.overall_status == UnitStatus.COMPLETED.value:
                completed_cnt += 1
                bg = QColor("#E6F7EC")
            elif st.overall_status == UnitStatus.FAILED.value:
                failed_cnt += 1
                bg = QColor("#FDECEC")
            elif st.overall_status == UnitStatus.IN_PROGRESS.value:
                in_prog_cnt += 1
                bg = QColor("#FEF9E2")

            vals = [
                str(idx + 1), st.folder_name, st.unit_code, st.unit_name, st.excel_file, st.excel_period,
                step_lbl, STATUS_VN.get(st.overall_status, st.overall_status), st.receipt_number,
                st.status_package, st.error_message,
            ]
            self._fill_row(idx, vals, bg)

        total = len(states)
        self.progress.setValue(int((completed_cnt / max(1, total)) * 100))
        self.lbl_stats.setText(
            f"Tổng: {total} | Hoàn thành: {completed_cnt} | Đang chạy: {in_prog_cnt} | "
            f"Chờ: {max(0, total - completed_cnt - failed_cnt - in_prog_cnt)} | Lỗi: {failed_cnt}"
        )
        self._apply_table_filter()

    def _on_unit_state_updated(self, _st: UnitState) -> None:
        self._refresh_table_from_state()

    def _on_start_run(self) -> None:
        if self._is_busy:
            return
        cfg = self._collect_config()
        active_root = self._active_queue_data_dir(cfg)
        if self._validated_units and self._validated_data_root and self._validated_data_root != active_root:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers(data_root_override=active_root)
        assert self._report_manager and self._state_manager and self._queue_manager
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        if self._engine is not None:
            try:
                self._engine.web_driver.close()
            except Exception:
                pass

        self._engine = WorkflowEngine(
            config=cfg,
            state_manager=self._state_manager,
            report_manager=self._report_manager,
            queue_manager=self._queue_manager,
            logger=logger,
            on_state_changed=self.bridge.state_signal.emit,
            on_queue_changed=self.bridge.queue_signal.emit,
            on_engine_stopped=self.bridge.finished_signal.emit,
        )

        self._set_controls_running(True)
        self._worker_thread = threading.Thread(
            target=self._engine.run_all,
            kwargs={
                "prevalidated_units": self._validated_units or None,
                "auto_watch_new_folders": (self._data_entry_source == "FOLDER"),
                "excluded_folders": set(self._excluded_folders) if self._excluded_folders else None,
            },
            daemon=True,
        )
        self._worker_thread.start()

    def _get_selected_row_keys(self) -> List[tuple]:
        rows = sorted({idx.row() for idx in self.table.selectionModel().selectedRows()})
        result = []
        for r in rows:
            fn_item = self.table.item(r, 1)
            code_item = self.table.item(r, 2)
            result.append((r, fn_item.text().strip() if fn_item else "", code_item.text().strip() if code_item else ""))
        return result

    def _on_run_selected(self) -> None:
        if self._is_busy:
            return
        selected = self._get_selected_row_keys()
        if not selected:
            QMessageBox.information(self, "Chưa chọn đơn vị", "Hãy chọn 1 hoặc nhiều dòng trên bảng trước khi chạy.")
            return

        by_code = {u.unit_code: u for u in self._validated_units}
        by_folder = {u.folder_name: u for u in self._validated_units}
        chosen: List[UnitInput] = []
        skipped_invalid: List[str] = []
        for _r, fn, code in selected:
            u = by_code.get(code) or by_folder.get(fn)
            if u is not None:
                if u.unit_code not in {x.unit_code for x in chosen}:
                    chosen.append(u)
            else:
                skipped_invalid.append(fn or code)

        if not chosen:
            QMessageBox.warning(self, "Không có đơn vị hợp lệ", "Các dòng chọn đều đang lỗi đầu vào hoặc chưa kiểm tra hàng đợi.")
            return

        cfg = self._collect_config()
        active_root = self._active_queue_data_dir(cfg)
        self._init_managers(data_root_override=active_root)
        assert self._report_manager and self._state_manager and self._queue_manager

        if cfg.hierarchy_levels == 3:
            start_modes = [
                ("Tự động tiếp tục từ bước dở dang (Mặc định — 3 cấp)", None),
                ("Bước 1: Chạy lại từ đầu (2A Cấp trên → 2B Cấp dưới → App → Duyệt & Đóng gói)", WorkflowStep.STEP_1_VALIDATE),
                ("Bước 2A: Trả hồ sơ trên Web (Bí thư Cấp trên / Tỉnh)", WorkflowStep.STEP_2A_WEB_UPPER_RETURN),
                ("Bước 2B: Trả hồ sơ trên Web (Bí thư Cấp dưới / Xã)", WorkflowStep.STEP_2_WEB_RETURN),
                ("Bước 3: Đăng nhập & Đồng bộ Desktop App", WorkflowStep.STEP_3_DESKTOP_LOGIN),
                ("Bước 5: Xóa dữ liệu cũ → Nhập Excel → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_5_DESKTOP_DELETE),
                ("Bước 6: Nhập file Excel → Kiểm tra → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_6_DESKTOP_IMPORT),
                ("Bước 7: Kiểm tra dữ liệu → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_7_DESKTOP_VERIFY),
                ("Bước 8: Giao nộp hồ sơ → Duyệt → Đóng gói", WorkflowStep.STEP_8_DESKTOP_SUBMIT),
                ("Bước 9: Phê duyệt trên Web → Đóng gói", WorkflowStep.STEP_9_WEB_APPROVE),
                ("Bước 10: Chỉ kiểm tra đủ đơn vị & Đóng gói", WorkflowStep.STEP_10_WEB_PACKAGE),
            ]
        else:
            start_modes = [
                ("Tự động tiếp tục từ bước dở dang (Mặc định — 2 cấp)", None),
                ("Bước 1: Chạy lại từ đầu (làm mới toàn bộ)", WorkflowStep.STEP_1_VALIDATE),
                ("Bước 2: Trả hồ sơ trên Web (Bí thư)", WorkflowStep.STEP_2_WEB_RETURN),
                ("Bước 3: Đăng nhập & Đồng bộ Desktop App", WorkflowStep.STEP_3_DESKTOP_LOGIN),
                ("Bước 5: Xóa dữ liệu cũ → Nhập Excel → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_5_DESKTOP_DELETE),
                ("Bước 6: Nhập file Excel → Kiểm tra → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_6_DESKTOP_IMPORT),
                ("Bước 7: Kiểm tra dữ liệu → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_7_DESKTOP_VERIFY),
                ("Bước 8: Giao nộp hồ sơ → Duyệt → Đóng gói", WorkflowStep.STEP_8_DESKTOP_SUBMIT),
                ("Bước 9: Phê duyệt trên Web → Đóng gói", WorkflowStep.STEP_9_WEB_APPROVE),
                ("Bước 10: Chỉ kiểm tra đủ đơn vị & Đóng gói", WorkflowStep.STEP_10_WEB_PACKAGE),
            ]

        labels = [m[0] for m in start_modes]
        unit_preview = ", ".join(f"{u.folder_name} ({u.unit_code})" for u in chosen[:4])
        if len(chosen) > 4:
            unit_preview += f" ... (+{len(chosen) - 4})"
        choice_lbl, ok_pick = QInputDialog.getItem(
            self,
            "Chọn bước bắt đầu cho đơn vị đang chọn",
            f"Đã chọn {len(chosen)} đơn vị: {unit_preview}\nChọn bước muốn tool thực hiện:",
            labels, 0, False,
        )
        if not ok_pick:
            return

        chosen_start_step = dict(start_modes).get(choice_lbl)
        if chosen_start_step is not None:
            for u in chosen:
                self._state_manager.ensure_unit(u)
                self._state_manager.set_start_step(u.unit_code, chosen_start_step)
        else:
            already_done = [u for u in chosen if self._state_manager.is_completed(u.unit_code)]
            if already_done:
                names = ", ".join(f"{u.folder_name} ({u.unit_code})" for u in already_done[:5])
                ans = QMessageBox.question(
                    self,
                    "Đơn vị đã hoàn thành trước đó",
                    f"Có {len(already_done)} đơn vị đã HOÀN THÀNH ({names}). Chạy lại từ đầu (Yes) hay bỏ qua (No)?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No | QMessageBox.StandardButton.Cancel,
                )
                if ans == QMessageBox.StandardButton.Cancel:
                    return
                if ans == QMessageBox.StandardButton.Yes:
                    for u in already_done:
                        self._state_manager.reset_unit(u.unit_code)
                else:
                    chosen = [u for u in chosen if not self._state_manager.is_completed(u.unit_code)]
                    if not chosen:
                        return

        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)
        if skipped_invalid:
            logger.warning(f"Bỏ qua {len(skipped_invalid)} dòng lỗi: {', '.join(skipped_invalid)}")

        if self._engine is not None:
            try:
                self._engine.web_driver.close()
            except Exception:
                pass

        self._engine = WorkflowEngine(
            config=cfg,
            state_manager=self._state_manager,
            report_manager=self._report_manager,
            queue_manager=self._queue_manager,
            logger=logger,
            on_state_changed=self.bridge.state_signal.emit,
            on_queue_changed=self.bridge.queue_signal.emit,
            on_engine_stopped=self.bridge.finished_signal.emit,
        )

        self._set_controls_running(True)
        self._worker_thread = threading.Thread(
            target=self._engine.run_all,
            kwargs={"prevalidated_units": chosen, "auto_watch_new_folders": False},
            daemon=True,
        )
        self._worker_thread.start()

    def _on_remove_selected(self) -> None:
        if self._is_busy:
            return
        selected = self._get_selected_row_keys()
        if not selected:
            QMessageBox.information(self, "Chưa chọn đơn vị", "Hãy chọn 1 hoặc nhiều dòng trên bảng để bỏ khỏi hàng đợi.")
            return
        preview = ", ".join(fn or code for _r, fn, code in selected[:6])
        ans = QMessageBox.question(
            self,
            "Bỏ đơn vị khỏi hàng đợi",
            f"Bỏ {len(selected)} đơn vị đang chọn khỏi hàng đợi chạy?\n({preview})\n\n"
            f"(KHÔNG xóa thư mục hoặc file Excel gốc trong DU_LIEU.)",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return

        remove_folders = {fn for _r, fn, _code in selected if fn}
        remove_codes = {code for _r, _fn, code in selected if code and code != "(Lỗi đầu vào)"}
        self._excluded_folders.update(remove_folders)
        self._validated_units = [
            u for u in self._validated_units if u.folder_name not in remove_folders and u.unit_code not in remove_codes
        ]
        self._preview_issues = [iss for iss in self._preview_issues if iss.folder_name not in remove_folders]

        if self._state_manager is not None:
            for code in remove_codes:
                self._state_manager.remove_unit(code)
            if self._report_manager is not None:
                try:
                    self._report_manager.export_excel(self._state_manager.all_states())
                except Exception:
                    pass

        if self._validated_units or self._preview_issues:
            self._render_preview_table(self._validated_units, self._preview_issues)
        else:
            self._refresh_table_from_state()
        self._update_queue_selection_buttons()

    def _on_manual_rescan(self) -> None:
        if (self._current_mode == AppMode.DATA_ENTRY and self._data_entry_source == "EXCEL") or self._queue_manager is None:
            self._on_preview_queue()
            return
        self.btn_rescan.setEnabled(False)

        def _worker():
            added, issues = self._queue_manager.scan_for_new_folders(force_immediate=True)
            self.bridge.rescan_done_signal.emit(added, issues)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_rescan_done(self, added: list, issues: list) -> None:
        self.btn_rescan.setEnabled(True)
        if issues:
            QMessageBox.warning(self, "Thư mục mới có lỗi", "\n".join(f"- [{i.folder_name}] {i.message}" for i in issues))
        elif added:
            self._refresh_table_from_state()
            QMessageBox.information(self, "Đã bổ sung hàng đợi", f"Đã thêm {len(added)} đơn vị mới vào cuối hàng đợi.")
        else:
            QMessageBox.information(self, "Quét bổ sung", "Không có thư mục đơn vị mới nào trong DU_LIEU.")

    def _on_emergency_stop(self) -> None:
        if self._account_engine and self._account_engine.is_running:
            self._account_engine.request_stop()
        if self._engine and self._engine.is_running:
            self._engine.request_emergency_stop()
        self.btn_stop.setEnabled(False)

    def _on_worker_finished(self, success: bool, message: str) -> None:
        self._set_controls_running(False)
        self._refresh_table_from_state()
        if success:
            QMessageBox.information(self, "Hoàn tất", message)
        else:
            QMessageBox.warning(self, "Tool đã dừng", f"{message}\n\nKiểm tra nhật ký và thư mục BAO_CAO trước khi chạy tiếp.")

    def _set_controls_running(self, running: bool) -> None:
        self._is_busy = running
        en = not running
        for b in (self.btn_nav_raw, self.btn_nav_m1, self.btn_nav_m2, self.btn_nav_m3):
            b.setEnabled(en)
        for b in (
            self.btn_tier_2, self.btn_tier_3, self.btn_src_folder, self.btn_src_excel,
            self.btn_settings, self.btn_health, self.btn_update,
            self.btn_pick_acc, self.btn_create_tpl, self.btn_pick_acc_m2, self.btn_create_tpl_m2,
            self.btn_pick_excel_src_m2, self.btn_pick_acc_m3, self.btn_create_tpl_m3, self.btn_pick_excel_src,
            self.btn_pick_data, self.btn_pick_data_adv,
            self.btn_m1_reload, self.btn_m1_run, self.btn_m1_resolve, self.btn_m1_org,
            self.btn_m3_preview, self.btn_m3_run_full,
            self.btn_preview, self.btn_manual_add, self.btn_rescan,
            self.btn_raw_add_zip, self.btn_raw_add_dir, self.btn_raw_clear, self.btn_raw_scan,
        ):
            b.setEnabled(en)
        self.btn_raw_export.setEnabled(en and len(self._raw_records) > 0)
        self.chk_pipeline_parallel.setEnabled(en)
        self.chk_pipeline_parallel_m3.setEnabled(en)
        self.ed_upper_secretary.setEnabled(en)
        self.ed_upper_sec_m2.setEnabled(en)
        self.ed_admin_user.setEnabled(en)
        self.ed_admin_pass.setEnabled(en)
        self.btn_toggle_admin_pass.setEnabled(en)
        self.btn_stop.setEnabled(running)
        self._update_queue_selection_buttons()
        self._update_mode1_selection_buttons()

    # ------------------------------------------------------------------
    # Utilities: Health Check, Open Report, Auto-Updater
    # ------------------------------------------------------------------
    def _on_health_check(self) -> None:
        if self._is_busy:
            return
        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_stats.setText("Đang kiểm tra kết nối Web & Desktop App...")

        def _worker():
            msgs = []
            web_drv = VTVLWebDriver(cfg, logger)
            desk_drv = VTVLDesktopDriver(cfg, logger)
            try:
                w_info = web_drv.inspect_diagnostics()
                msgs.append(f"Web OK: {w_info['url']}\nTitle: {w_info['title']} | Login form: {w_info['has_login_form']}")
            except Exception as exc:
                msgs.append(f"Web LỖI: {exc}")
            finally:
                web_drv.close()
            try:
                d_info = desk_drv.inspect_diagnostics()
                msgs.append(
                    f"Desktop UIA OK: {d_info['window_title']} ({d_info['class_name']})\n"
                    f"Controls: {d_info['uia_controls_count']} | Login screen: {d_info['is_login_screen']}"
                )
            except Exception as exc:
                msgs.append(f"Desktop UIA LỖI: {exc}")
            finally:
                desk_drv.close()
            self.bridge.health_done_signal.emit("\n\n".join(msgs))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_health_done(self, result_text: str) -> None:
        self._set_controls_running(False)
        self.lbl_stats.setText("Đã hoàn tất kiểm tra kết nối Web & Desktop App.")
        QMessageBox.information(self, "Kết quả kiểm tra kết nối", result_text)

    def _on_open_report_dir(self) -> None:
        path = Path(self.ed_report_dir.text().strip() or str(get_app_base_dir() / "BAO_CAO"))
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(str(path))

    def _on_check_update(self) -> None:
        if self._is_work_active():
            QMessageBox.warning(self, "Không thể cập nhật khi đang chạy", "Hãy chờ chạy xong hoặc bấm DỪNG KHẨN CẤP trước.")
            return
        self._updating_now = True
        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_stats.setText(f"Đang kiểm tra bản cập nhật từ GitHub (hiện tại: v{APP_VERSION})...")

        def _worker():
            try:
                rel = check_latest_release()
                self.bridge.update_check_done_signal.emit(rel, "")
            except Exception as exc:
                self.bridge.update_check_done_signal.emit(None, str(exc))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_check_done(self, release: Optional[ReleaseInfo], err: str) -> None:
        if err or release is None:
            self._updating_now = False
            self._set_controls_running(False)
            self.lbl_stats.setText("Kiểm tra cập nhật không thành công.")
            QMessageBox.warning(self, "Kiểm tra cập nhật", err or "Không đọc được thông tin bản phát hành.")
            return

        if not is_newer_version(release.version, APP_VERSION):
            self._updating_now = False
            self._set_controls_running(False)
            self.lbl_stats.setText(f"Đang dùng phiên bản mới nhất (v{APP_VERSION}).")
            QMessageBox.information(
                self, "Đã là bản mới nhất", f"Bạn đang sử dụng phiên bản mới nhất: v{APP_VERSION} ({release.tag_name})."
            )
            return

        size_txt = f" ({release.portable_zip_size / (1024 * 1024):.1f} MB)" if release.portable_zip_size > 0 else ""
        notes_preview = (release.notes[:800] + ("..." if len(release.notes) > 800 else "")) if release.notes else "(Không có ghi chú)"
        ans = QMessageBox.question(
            self,
            f"Có bản cập nhật mới {release.tag_name}",
            f"Phiên bản hiện tại: v{APP_VERSION}\n"
            f"Phiên bản mới nhất: {release.tag_name}{size_txt}\n\n"
            f"Nội dung cập nhật:\n{notes_preview}\n\n"
            f"Tải và tự động cập nhật ngay?\n"
            f"• Phần mềm sẽ TỰ TẮT, cài bản mới rồi TỰ MỞ LẠI (giữ nguyên DU_LIEU, BAO_CAO, config.json).",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            self._updating_now = False
            self._set_controls_running(False)
            self.lbl_stats.setText(f"Có bản cập nhật mới {release.tag_name} (chưa cài đặt).")
            return

        self.progress.setValue(0)
        self.lbl_stats.setText(f"Đang tải bản cập nhật {release.tag_name} từ GitHub...")

        def _dl_worker():
            try:
                payload_root, is_frozen = download_and_stage_update(
                    release,
                    progress_cb=lambda done, total: self.bridge.update_progress_signal.emit(done, total),
                )
                self.bridge.update_download_done_signal.emit(payload_root, is_frozen, "")
            except Exception as exc:
                self.bridge.update_download_done_signal.emit(None, False, str(exc))

        threading.Thread(target=_dl_worker, daemon=True).start()

    def _on_update_progress(self, downloaded: int, total: int) -> None:
        if total > 0:
            pct = min(100, int((downloaded * 100) / total))
            self.progress.setValue(pct)
            self.lbl_stats.setText(
                f"Đang tải bản cập nhật... {downloaded / (1024 * 1024):.1f} / {total / (1024 * 1024):.1f} MB ({pct}%)"
            )
        else:
            self.lbl_stats.setText(f"Đang tải bản cập nhật... {downloaded / (1024 * 1024):.1f} MB")

    def _on_update_download_done(self, payload_root: Optional[Path], is_frozen: bool, err: str) -> None:
        if err or payload_root is None:
            self._updating_now = False
            self._set_controls_running(False)
            self.lbl_stats.setText("Tải bản cập nhật thất bại.")
            QMessageBox.critical(self, "Lỗi cập nhật phần mềm", err or "Không thể tải gói cập nhật.")
            return

        try:
            try:
                self._collect_config()
            except Exception:
                pass
            if self._engine is not None:
                try:
                    self._engine.web_driver.close()
                except Exception:
                    pass
            self.progress.setValue(100)
            self.lbl_stats.setText("Đã tải xong! Đang tự động tắt để cài bản mới và mở lại...")
            QApplication.processEvents()
            launch_self_update_and_exit_script(payload_root, is_frozen=is_frozen, spawn_updater=True)
        except Exception as exc:
            self._updating_now = False
            self._set_controls_running(False)
            QMessageBox.critical(self, "Lỗi cài đặt cập nhật", str(exc))
            return

        self.close()
        app = QApplication.instance()
        if app is not None:
            app.quit()
        QTimer.singleShot(350, lambda: os._exit(0))

    def closeEvent(self, event) -> None:
        if self._account_engine is not None:
            try:
                self._account_engine.request_stop()
            except Exception:
                pass
        if self._engine is not None:
            try:
                self._engine.request_emergency_stop()
            except Exception:
                pass
            try:
                self._engine.web_driver.close()
            except Exception:
                pass
        super().closeEvent(event)


def run_gui() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("VTVL.AutoTool.Desktop.v2")
        except Exception:
            pass
    app = QApplication([])
    app.setStyle("Fusion")
    app.setFont(QFont("Segoe UI", 9))
    for fname in ("vtvl_logo.png", "vtvl_logo.ico"):
        p = get_asset_path(fname)
        if p.exists():
            icon = QIcon(str(p))
            if not icon.isNull():
                app.setWindowIcon(icon)
                break
    win = MainWindow()
    win.show()
    app.exec()
