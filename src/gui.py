"""PySide6 Windows GUI for VTVL Auto Tool v2.0.0 (3 unified modes + 100% local Excel)."""
from __future__ import annotations

import os
import threading
from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtGui import QColor, QFont, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QSplitter,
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
    APP_MODE_LABELS,
    APP_TITLE,
    APP_VERSION,
    DEFAULT_ADMIN_CDP_URL,
    STEP_DISPLAY_NAMES,
    AppMode,
    UnitStatus,
    WorkflowStep,
    get_app_base_dir,
)
from .desktop_driver import VTVLDesktopDriver
from .excel_matcher import (
    export_match_report_xlsx,
    materialize_du_lieu,
    reconcile_accounts_with_excels,
)
from .logger_setup import get_secret_masker, setup_logger
from .models import EmergencyStopError, RunConfig, UnitInput, UnitState
from .queue_manager import QueueManager
from .report_exporter import STATUS_VN, ReportManager
from .state_manager import StateManager
from .updater import (
    ReleaseInfo,
    check_latest_release,
    download_and_stage_update,
    is_newer_version,
    launch_self_update_and_exit_script,
)
from .validator import validate_all_folders
from .web_driver import VTVLWebDriver
from .workflow_engine import WorkflowEngine


def _mask_pwd_cell(pwd: str) -> str:
    if not pwd:
        return ""
    return f"•••••• ({len(pwd)})"


class WorkerBridge(QObject):
    log_signal = Signal(str, str)
    state_signal = Signal(object)
    queue_signal = Signal()
    finished_signal = Signal(bool, str)
    preview_done_signal = Signal(object, object)
    health_done_signal = Signal(str)
    rescan_done_signal = Signal(object, object)
    update_check_done_signal = Signal(object, str)
    update_progress_signal = Signal(int, int)
    update_download_done_signal = Signal(object, bool, str)
    # v2.0.0 Mode 1 / Mode 3 signals
    account_table_refresh_signal = Signal()
    account_op_done_signal = Signal(bool, str)
    match_done_signal = Signal(object, str)
    status_label_signal = Signal(str)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_TITLE} (v{APP_VERSION})")
        self.resize(1420, 900)

        self.config: RunConfig = load_config()
        self.bridge = WorkerBridge()
        self.bridge.log_signal.connect(self._append_log)
        self.bridge.state_signal.connect(self._on_unit_state_updated)
        self.bridge.queue_signal.connect(self._refresh_table_from_state)
        self.bridge.finished_signal.connect(self._on_worker_finished)
        self.bridge.preview_done_signal.connect(self._on_preview_done)
        self.bridge.health_done_signal.connect(self._on_health_done)
        self.bridge.rescan_done_signal.connect(self._on_rescan_done)
        self.bridge.update_check_done_signal.connect(self._on_update_check_done)
        self.bridge.update_progress_signal.connect(self._on_update_progress)
        self.bridge.update_download_done_signal.connect(self._on_update_download_done)
        self.bridge.account_table_refresh_signal.connect(self._reload_account_excel_table)
        self.bridge.account_op_done_signal.connect(self._on_account_op_done)
        self.bridge.match_done_signal.connect(self._on_match_done)
        self.bridge.status_label_signal.connect(self.lbl_stats_set_safe)

        self._validated_units: List[UnitInput] = []
        self._validated_data_root: str = ""
        self._preview_issues: list = []
        self._excluded_folders: set = set()
        self._state_manager: Optional[StateManager] = None
        self._report_manager: Optional[ReportManager] = None
        self._queue_manager: Optional[QueueManager] = None
        self._engine: Optional[WorkflowEngine] = None
        self._account_engine: Optional[AccountWorkflowEngine] = None
        self._worker_thread: Optional[threading.Thread] = None
        self._is_busy = False
        self._current_mode: AppMode = AppMode.DATA_ENTRY
        self._hierarchy_levels: int = 2
        self._last_match_report: Optional[MatchReport] = None

        self._build_ui()
        self._load_config_into_ui()

        # Emergency stop global hotkey Ctrl+Shift+Q
        shortcut = QShortcut(QKeySequence("Ctrl+Shift+Q"), self)
        shortcut.activated.connect(self._on_emergency_stop)

    def lbl_stats_set_safe(self, text: str) -> None:
        self.lbl_stats.setText(text)

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(10, 8, 10, 10)
        root_layout.setSpacing(7)

        # ==== ROW 0: Unified Mode Bar + Secretary Toggle + Update ====
        top_bar = QFrame()
        top_bar.setObjectName("topBarFrame")
        top_bar.setFrameShape(QFrame.Shape.StyledPanel)
        top_bar.setStyleSheet("#topBarFrame { background-color: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 6px; }")
        top_lay = QHBoxLayout(top_bar)
        top_lay.setContentsMargins(10, 6, 10, 6)
        top_lay.setSpacing(8)

        lbl_mode = QLabel("Chế độ:")
        lbl_mode_font = lbl_mode.font()
        lbl_mode_font.setBold(True)
        lbl_mode.setFont(lbl_mode_font)
        top_lay.addWidget(lbl_mode)

        self.mode_btn_group = QButtonGroup(self)
        self.mode_btn_group.setExclusive(True)
        self._mode_buttons: dict[AppMode, QPushButton] = {}
        mode_btn_style = (
            "QPushButton { padding: 6px 14px; font-weight: bold; border: 1px solid #94A3B8; "
            "border-radius: 4px; background-color: #FFFFFF; color: #1E293B; } "
            "QPushButton:checked { background-color: #1D4ED8; color: #FFFFFF; border-color: #1E40AF; } "
            "QPushButton:hover:!checked { background-color: #E2E8F0; }"
        )
        for m in (AppMode.ACCOUNT_SETUP, AppMode.DATA_ENTRY, AppMode.FULL_PIPELINE):
            btn = QPushButton(APP_MODE_LABELS[m])
            btn.setCheckable(True)
            btn.setStyleSheet(mode_btn_style)
            btn.clicked.connect(lambda _chk, mode=m: self._set_mode(mode))
            self.mode_btn_group.addButton(btn)
            self._mode_buttons[m] = btn
            top_lay.addWidget(btn)

        top_lay.addSpacing(8)
        tier_pill = QFrame()
        tier_pill.setObjectName("tierPill")
        tier_pill.setStyleSheet("#tierPill { background-color: #DBEAFE; border: 1px solid #60A5FA; border-radius: 5px; }")
        tier_pill_lay = QHBoxLayout(tier_pill)
        tier_pill_lay.setContentsMargins(8, 3, 6, 3)
        tier_pill_lay.setSpacing(5)

        lbl_tier = QLabel("Loại cấp:")
        tier_font = lbl_tier.font()
        tier_font.setBold(True)
        lbl_tier.setFont(tier_font)
        lbl_tier.setStyleSheet("color: #1E3A8A;")
        tier_pill_lay.addWidget(lbl_tier)

        tier_btn_style = (
            "QPushButton { padding: 4px 10px; font-weight: bold; border: 1px solid #93C5FD; "
            "border-radius: 4px; background-color: #FFFFFF; color: #1E3A8A; } "
            "QPushButton:checked { background-color: #0369A1; color: #FFFFFF; border-color: #075985; } "
            "QPushButton:hover:!checked { background-color: #EFF6FF; }"
        )
        self.tier_btn_group = QButtonGroup(self)
        self.tier_btn_group.setExclusive(True)
        self.btn_tier_2 = QPushButton("2 cấp (1 Bí thư)")
        self.btn_tier_2.setCheckable(True)
        self.btn_tier_2.setStyleSheet(tier_btn_style)
        self.btn_tier_2.setToolTip(
            "Loại 2 cấp (mặc định): 1 TK Bí thư (Web) + 1 TK Nhập liệu (App).\n"
            "File thong_tin.txt gồm ĐÚNG 3 dòng: Dòng 1 TK|MK Bí thư, Dòng 2 TK|MK đơn vị, Dòng 3 Mã đơn vị."
        )
        self.btn_tier_2.clicked.connect(lambda _chk: self._set_hierarchy_levels(2))

        self.btn_tier_3 = QPushButton("3 cấp (2 Bí thư)")
        self.btn_tier_3.setCheckable(True)
        self.btn_tier_3.setStyleSheet(tier_btn_style)
        self.btn_tier_3.setToolTip(
            "Loại 3 cấp: 2 TK Bí thư (Cấp trên/Tỉnh trả về + Cấp dưới/Xã trả về, duyệt & đóng gói) + 1 TK Nhập liệu (App).\n"
            "File thong_tin.txt gồm ĐÚNG 4 dòng: Dòng 1 TK|MK Bí thư Cấp trên, Dòng 2 TK|MK Bí thư Cấp dưới, Dòng 3 TK|MK đơn vị, Dòng 4 Mã đơn vị."
        )
        self.btn_tier_3.clicked.connect(lambda _chk: self._set_hierarchy_levels(3))

        self.tier_btn_group.addButton(self.btn_tier_2)
        self.tier_btn_group.addButton(self.btn_tier_3)
        tier_pill_lay.addWidget(self.btn_tier_2)
        tier_pill_lay.addWidget(self.btn_tier_3)
        top_lay.addWidget(tier_pill)

        top_lay.addStretch()

        self.btn_update = QPushButton("Cập nhật phần mềm")
        self.btn_update.setStyleSheet(
            "QPushButton { background-color: #00695C; color: white; font-weight: bold; padding: 5px 10px; border-radius: 4px; } "
            "QPushButton:disabled { background-color: #8FB8B2; }"
        )
        self.btn_update.clicked.connect(self._on_check_update)
        top_lay.addWidget(self.btn_update)

        root_layout.addWidget(top_bar)

        # ==== ROW 1: Card A — Account Excel & Unordered Excel Source Folder (Modes 1 & 3) ====
        self.acc_box = QGroupBox("Nguồn Excel tài khoản & Thư mục file kê khai (100% Excel cục bộ)")
        acc_form = QFormLayout(self.acc_box)
        acc_form.setContentsMargins(10, 8, 10, 8)
        acc_form.setSpacing(6)

        self.ed_acc_excel = QLineEdit()
        self.ed_acc_excel.setPlaceholderText("Chọn file Excel danh sách tài khoản (.xlsx — hỗ trợ mẫu gọn mới & mẫu A:AA cũ)...")
        btn_pick_acc = QPushButton("Chọn file...")
        btn_pick_acc.clicked.connect(self._pick_account_excel)
        btn_create_tpl = QPushButton("Tạo Excel mẫu")
        btn_create_tpl.setStyleSheet("QPushButton { background-color: #059669; color: white; font-weight: bold; padding: 4px 10px; }")
        btn_create_tpl.clicked.connect(self._on_create_template_xlsx)
        btn_open_acc = QPushButton("Mở Excel")
        btn_open_acc.clicked.connect(self._on_open_account_excel)
        acc_form.addRow(
            "File Excel tài khoản (.xlsx):",
            self._hbox(self.ed_acc_excel, btn_pick_acc, btn_create_tpl, btn_open_acc),
        )

        self.ed_excel_src_dir = QLineEdit()
        self.ed_excel_src_dir.setPlaceholderText("Chọn thư mục chứa các file Excel kê khai lộn xộn (tên file có mã CP-..., QH-..., Đ-...)...")
        self.btn_pick_excel_src = QPushButton("Chọn thư mục...")
        self.btn_pick_excel_src.clicked.connect(
            lambda: self._pick_dir(self.ed_excel_src_dir, "Chọn thư mục chứa các file Excel kê khai lộn xộn")
        )
        self.btn_match_now = QPushButton("Ghép & Đối soát → DU_LIEU")
        self.btn_match_now.setStyleSheet("QPushButton { background-color: #7C3AED; color: white; font-weight: bold; padding: 4px 10px; }")
        self.btn_match_now.clicked.connect(self._on_reconcile_and_materialize)
        self.row_excel_src_widget = self._hbox(self.ed_excel_src_dir, self.btn_pick_excel_src, self.btn_match_now)
        self.lbl_excel_src = QLabel("Thư mục Excel kê khai:")
        acc_form.addRow(self.lbl_excel_src, self.row_excel_src_widget)

        self.lbl_upper_sec = QLabel("TK Bí thư Cấp trên (3 cấp):")
        self.ed_upper_secretary = QLineEdit()
        self.ed_upper_secretary.setPlaceholderText(
            "TK_bi_thu_cap_tren | MatKhau — chỉ điền khi ghép file 3 cấp từ Excel (Chế độ 2 đọc trực tiếp dòng 1 thong_tin.txt)"
        )
        acc_form.addRow(self.lbl_upper_sec, self.ed_upper_secretary)

        acc_opts = QHBoxLayout()
        acc_opts.addWidget(QLabel("Lọc Xã/phường:"))
        self.ed_filter_ward = QLineEdit()
        self.ed_filter_ward.setPlaceholderText("Để trống = chạy tất cả")
        self.ed_filter_ward.setMaximumWidth(240)
        acc_opts.addWidget(self.ed_filter_ward)

        self.chk_acc_retry = QCheckBox("Chạy lại dòng lỗi")
        self.chk_acc_dryrun = QCheckBox("Chạy thử (Dry-run)")
        self.chk_must_change_reset = QCheckBox("Reset cả TK đang 'Phải đổi MK'")
        self.chk_must_change_reset.setToolTip(
            "Mặc định bỏ qua TK đang ở trạng thái 'Phải đổi mật khẩu' trên web để không làm hỏng MK tạm cũ. "
            "Chỉ tích khi bạn muốn cấp lại MK tạm mới cho các TK này."
        )
        acc_opts.addSpacing(12)
        acc_opts.addWidget(self.chk_acc_retry)
        acc_opts.addWidget(self.chk_acc_dryrun)
        acc_opts.addWidget(self.chk_must_change_reset)
        acc_opts.addStretch()
        acc_form.addRow("Tùy chọn Lấy/Đổi MK:", acc_opts)

        root_layout.addWidget(self.acc_box)

        # ==== ROW 2: Card B — Data Entry Config (Modes 2 & 3) ====
        self.cfg_box = QGroupBox("Cấu hình Nhập liệu & vận hành (DU_LIEU / BAO_CAO / Desktop App)")
        cfg_grid = QHBoxLayout(self.cfg_box)
        cfg_grid.setContentsMargins(10, 8, 10, 8)

        left_form = QFormLayout()
        self.ed_data_dir = QLineEdit()
        btn_data = QPushButton("Chọn...")
        btn_data.clicked.connect(lambda: self._pick_dir(self.ed_data_dir, "Chọn thư mục DU_LIEU"))
        left_form.addRow("Thư mục DU_LIEU:", self._hbox(self.ed_data_dir, btn_data))

        self.ed_report_dir = QLineEdit()
        btn_rep = QPushButton("Chọn...")
        btn_rep.clicked.connect(lambda: self._pick_dir(self.ed_report_dir, "Chọn thư mục BAO_CAO"))
        left_form.addRow("Thư mục BAO_CAO:", self._hbox(self.ed_report_dir, btn_rep))

        self.ed_desktop_exe = QLineEdit()
        btn_exe = QPushButton("Chọn...")
        btn_exe.clicked.connect(self._pick_exe)
        left_form.addRow("File Kê khai VTVL (.exe):", self._hbox(self.ed_desktop_exe, btn_exe))

        self.ed_web_url = QLineEdit()
        left_form.addRow("URL Cổng Web:", self.ed_web_url)

        right_form = QFormLayout()
        self.ed_period = QLineEdit()
        self.ed_period.setPlaceholderText("VD: Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026")
        right_form.addRow("Kỳ kê khai (theo đợt):", self.ed_period)

        self.ed_reason = QLineEdit()
        right_form.addRow("Lý do trả lại / Giải trình:", self.ed_reason)

        nums_row = QHBoxLayout()
        self.sp_retries = QSpinBox()
        self.sp_retries.setRange(1, 10)
        self.sp_timeout = QSpinBox()
        self.sp_timeout.setRange(10, 300)
        self.sp_stability = QSpinBox()
        self.sp_stability.setRange(2, 60)
        self.sp_cdp = QSpinBox()
        self.sp_cdp.setRange(1024, 65535)
        nums_row.addWidget(QLabel("Thử lại:"))
        nums_row.addWidget(self.sp_retries)
        nums_row.addWidget(QLabel("Timeout(s):"))
        nums_row.addWidget(self.sp_timeout)
        nums_row.addWidget(QLabel("Chờ thư mục mới(s):"))
        nums_row.addWidget(self.sp_stability)
        nums_row.addWidget(QLabel("CDP:"))
        nums_row.addWidget(self.sp_cdp)
        right_form.addRow("Tham số ổn định:", nums_row)

        opts_row = QHBoxLayout()
        self.chk_chrome = QCheckBox("Dùng Google Chrome cài sẵn")
        self.chk_headless = QCheckBox("Chạy ẩn trình duyệt Web")
        self.chk_continue_on_error = QCheckBox("Đơn vị lỗi → ghi log, chuyển đơn vị khác")
        opts_row.addWidget(self.chk_chrome)
        opts_row.addWidget(self.chk_headless)
        opts_row.addWidget(self.chk_continue_on_error)
        opts_row.addStretch()
        right_form.addRow("Tùy chọn chạy:", opts_row)

        cfg_grid.addLayout(left_form, 1)
        cfg_grid.addLayout(right_form, 1)
        root_layout.addWidget(self.cfg_box)

        # ==== ROW 3: Mode-Specific Action Bars + Shared Emergency Stop ====
        action_outer = QHBoxLayout()

        # --- Mode 1 Action Buttons ---
        self.bar_mode1 = QWidget()
        m1_lay = QHBoxLayout(self.bar_mode1)
        m1_lay.setContentsMargins(0, 0, 0, 0)
        m1_lay.setSpacing(6)

        self.btn_m1_reload = QPushButton("1. Xem trước Excel TK")
        self.btn_m1_reload.setMinimumHeight(36)
        self.btn_m1_reload.clicked.connect(self._on_preview_account_excel)

        self.btn_m1_run = QPushButton("2. Bắt đầu Lấy & Đổi TK/MK")
        self.btn_m1_run.setMinimumHeight(36)
        self.btn_m1_run.setStyleSheet(
            "QPushButton { background-color: #1B6B3A; color: white; font-weight: bold; padding: 0 14px; } "
            "QPushButton:disabled { background-color: #9EB5A7; }"
        )
        self.btn_m1_run.clicked.connect(self._on_run_mode1_account_setup)

        self.btn_m1_resolve = QPushButton("Tự dò TK (F/K)")
        self.btn_m1_resolve.setMinimumHeight(36)
        self.btn_m1_resolve.setStyleSheet("QPushButton { background-color: #4F46E5; color: white; font-weight: bold; padding: 0 10px; }")
        self.btn_m1_resolve.clicked.connect(self._on_run_resolve_accounts)

        self.btn_m1_org = QPushButton("Lấy Mã cơ quan (/to-chuc)")
        self.btn_m1_org.setMinimumHeight(36)
        self.btn_m1_org.setStyleSheet("QPushButton { background-color: #D97706; color: white; font-weight: bold; padding: 0 10px; }")
        self.btn_m1_org.clicked.connect(self._on_run_fetch_org_codes)

        for b in (self.btn_m1_reload, self.btn_m1_run, self.btn_m1_resolve, self.btn_m1_org):
            m1_lay.addWidget(b)
        action_outer.addWidget(self.bar_mode1)

        # --- Mode 2 Action Buttons (100% of v1.1.1 preserved!) ---
        self.bar_mode2 = QWidget()
        m2_lay = QHBoxLayout(self.bar_mode2)
        m2_lay.setContentsMargins(0, 0, 0, 0)
        m2_lay.setSpacing(6)

        self.btn_preview = QPushButton("1. Xem trước & Kiểm tra hàng đợi")
        self.btn_preview.setMinimumHeight(36)
        self.btn_preview.clicked.connect(self._on_preview_queue)

        self.btn_start = QPushButton("2. Bắt đầu / Tiếp tục chạy")
        self.btn_start.setMinimumHeight(36)
        self.btn_start.setEnabled(False)
        self.btn_start.setStyleSheet(
            "QPushButton { background-color: #1B6B3A; color: white; font-weight: bold; padding: 0 14px; } "
            "QPushButton:disabled { background-color: #9EB5A7; }"
        )
        self.btn_start.clicked.connect(self._on_start_run)

        self.btn_run_selected = QPushButton("Chạy đơn vị đang chọn")
        self.btn_run_selected.setMinimumHeight(36)
        self.btn_run_selected.setEnabled(False)
        self.btn_run_selected.setStyleSheet(
            "QPushButton { background-color: #1565C0; color: white; font-weight: bold; padding: 0 12px; } "
            "QPushButton:disabled { background-color: #9BB5D1; }"
        )
        self.btn_run_selected.clicked.connect(self._on_run_selected)

        self.btn_remove_selected = QPushButton("Xóa khỏi hàng đợi")
        self.btn_remove_selected.setMinimumHeight(36)
        self.btn_remove_selected.setEnabled(False)
        self.btn_remove_selected.setStyleSheet(
            "QPushButton { background-color: #B26A00; color: white; font-weight: bold; padding: 0 12px; } "
            "QPushButton:disabled { background-color: #D2BA96; }"
        )
        self.btn_remove_selected.clicked.connect(self._on_remove_selected)

        self.btn_rescan = QPushButton("Quét bổ sung hàng đợi")
        self.btn_rescan.setMinimumHeight(36)
        self.btn_rescan.clicked.connect(self._on_manual_rescan)

        self.btn_health = QPushButton("Kiểm tra kết nối Web & App")
        self.btn_health.setMinimumHeight(36)
        self.btn_health.clicked.connect(self._on_health_check)

        self.btn_open_report = QPushButton("Mở thư mục BAO_CAO")
        self.btn_open_report.setMinimumHeight(36)
        self.btn_open_report.clicked.connect(self._on_open_report_dir)

        for b in (
            self.btn_preview,
            self.btn_start,
            self.btn_run_selected,
            self.btn_remove_selected,
            self.btn_rescan,
            self.btn_health,
            self.btn_open_report,
        ):
            m2_lay.addWidget(b)
        action_outer.addWidget(self.bar_mode2)

        # --- Mode 3 Action Buttons (Toàn trình) ---
        self.bar_mode3 = QWidget()
        m3_lay = QHBoxLayout(self.bar_mode3)
        m3_lay.setContentsMargins(0, 0, 0, 0)
        m3_lay.setSpacing(6)

        self.btn_m3_preview = QPushButton("1. Kiểm tra Excel & Đối soát")
        self.btn_m3_preview.setMinimumHeight(36)
        self.btn_m3_preview.clicked.connect(self._on_reconcile_and_materialize)

        self.btn_m3_run_full = QPushButton("2. Chạy Toàn trình (Lấy/Đổi MK → Ghép → Nhập liệu)")
        self.btn_m3_run_full.setMinimumHeight(36)
        self.btn_m3_run_full.setStyleSheet(
            "QPushButton { background-color: #1B6B3A; color: white; font-weight: bold; padding: 0 16px; } "
            "QPushButton:disabled { background-color: #9EB5A7; }"
        )
        self.btn_m3_run_full.clicked.connect(self._on_run_mode3_full_pipeline)

        self.btn_m3_run_sel = QPushButton("Chạy đơn vị đang chọn")
        self.btn_m3_run_sel.setMinimumHeight(36)
        self.btn_m3_run_sel.setEnabled(False)
        self.btn_m3_run_sel.setStyleSheet(
            "QPushButton { background-color: #1565C0; color: white; font-weight: bold; padding: 0 12px; } "
            "QPushButton:disabled { background-color: #9BB5D1; }"
        )
        self.btn_m3_run_sel.clicked.connect(self._on_run_selected)

        self.btn_m3_remove = QPushButton("Xóa khỏi hàng đợi")
        self.btn_m3_remove.setMinimumHeight(36)
        self.btn_m3_remove.setEnabled(False)
        self.btn_m3_remove.setStyleSheet(
            "QPushButton { background-color: #B26A00; color: white; font-weight: bold; padding: 0 12px; } "
            "QPushButton:disabled { background-color: #D2BA96; }"
        )
        self.btn_m3_remove.clicked.connect(self._on_remove_selected)

        self.btn_m3_report = QPushButton("Mở thư mục BAO_CAO")
        self.btn_m3_report.setMinimumHeight(36)
        self.btn_m3_report.clicked.connect(self._on_open_report_dir)

        for b in (self.btn_m3_preview, self.btn_m3_run_full, self.btn_m3_run_sel, self.btn_m3_remove, self.btn_m3_report):
            m3_lay.addWidget(b)
        action_outer.addWidget(self.bar_mode3)

        action_outer.addStretch()

        self.btn_stop = QPushButton("DỪNG KHẨN CẤP (Ctrl+Shift+Q)")
        self.btn_stop.setMinimumHeight(36)
        self.btn_stop.setEnabled(False)
        self.btn_stop.setStyleSheet(
            "QPushButton { background-color: #C62828; color: white; font-weight: bold; padding: 0 14px; } "
            "QPushButton:disabled { background-color: #D9A0A0; }"
        )
        self.btn_stop.clicked.connect(self._on_emergency_stop)
        action_outer.addWidget(self.btn_stop)

        root_layout.addLayout(action_outer)

        # ==== ROW 4: KPI Summary & Progress ====
        kpi_row = QHBoxLayout()
        self.lbl_stats = QLabel("Sẵn sàng. Chọn chế độ ở thanh trên để bắt đầu.")
        self.lbl_stats.setStyleSheet("font-weight: bold; color: #1F4E78;")
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedWidth(240)
        kpi_row.addWidget(self.lbl_stats, 1)
        kpi_row.addWidget(self.progress)
        root_layout.addLayout(kpi_row)

        # ==== ROW 5: Splitter — Table (Top) + Live Masked Log (Bottom) ====
        splitter = QSplitter(Qt.Orientation.Vertical)

        self.table = QTableWidget(0, 11)
        self._configure_queue_table_headers()
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setStretchLastSection(True)

        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMaximumBlockCount(4000)
        self.log_box.setFont(QFont("Consolas", 9))

        splitter.addWidget(self.table)
        splitter.addWidget(self.log_box)
        splitter.setSizes([450, 210])
        root_layout.addWidget(splitter, 1)

    def _configure_queue_table_headers(self) -> None:
        self.table.setColumnCount(11)
        self.table.setHorizontalHeaderLabels([
            "STT",
            "Thư mục",
            "Mã đơn vị",
            "Tên đơn vị (Excel C3)",
            "File Excel",
            "Kỳ Excel",
            "Bước hiện tại",
            "Trạng thái",
            "Số biên nhận",
            "Trạng thái đóng gói",
            "Lỗi / Ghi chú",
        ])
        widths = [48, 135, 165, 220, 210, 135, 210, 115, 120, 190]
        for i, w in enumerate(widths):
            self.table.setColumnWidth(i, w)

    def _configure_account_table_headers(self) -> None:
        self.table.setColumnCount(12)
        self.table.setHorizontalHeaderLabels([
            "STT",
            "Hàng",
            "Xã, phường",
            "Đơn vị",
            "Mã hồ sơ",
            "TK nhập liệu",
            "MK nhập liệu",
            "TT Đổi MK ĐV",
            "TK bí thư",
            "MK bí thư",
            "TT Đổi MK BT",
            "TT Web / Ghi chú",
        ])
        widths = [46, 52, 145, 215, 160, 175, 105, 120, 155, 105, 120]
        for i, w in enumerate(widths):
            self.table.setColumnWidth(i, w)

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
    # Mode Switching & Configuration Persistence
    # ------------------------------------------------------------------
    def _set_mode(self, mode: AppMode) -> None:
        if self._is_busy:
            self._mode_buttons[self._current_mode].setChecked(True)
            return
        self._current_mode = mode
        self._mode_buttons[mode].setChecked(True)

        is_m1 = mode == AppMode.ACCOUNT_SETUP
        is_m2 = mode == AppMode.DATA_ENTRY
        is_m3 = mode == AppMode.FULL_PIPELINE

        self.acc_box.setVisible(is_m1 or is_m3)
        self.cfg_box.setVisible(is_m2 or is_m3)
        self.bar_mode1.setVisible(is_m1)
        self.bar_mode2.setVisible(is_m2)
        self.bar_mode3.setVisible(is_m3)
        # In Mode 3, '1. Kiểm tra Excel & Đối soát' is already on the primary action bar -> hide duplicate button in Card A
        self.btn_match_now.setVisible(is_m1)
        show_upper_input = (self._hierarchy_levels == 3) and (is_m1 or is_m3)
        self.lbl_upper_sec.setVisible(show_upper_input)
        self.ed_upper_secretary.setVisible(show_upper_input)

        if is_m1:
            self._configure_account_table_headers()
            if self.ed_acc_excel.text().strip() and Path(self.ed_acc_excel.text().strip()).exists():
                self._reload_account_excel_table()
            else:
                self.table.setRowCount(0)
                self.lbl_stats.setText("Chế độ 1 (Lấy & đổi TK/MK): Chọn File Excel tài khoản (.xlsx) hoặc bấm 'Tạo Excel mẫu'.")
        else:
            self._configure_queue_table_headers()
            if self._validated_units or self._preview_issues:
                self._render_preview_table(self._validated_units, self._preview_issues)
            elif self._state_manager is not None:
                self._refresh_table_from_state()
            else:
                self.table.setRowCount(0)
                if is_m2:
                    self.lbl_stats.setText("Chế độ 2 (Nhập liệu): Bấm '1. Xem trước & Kiểm tra hàng đợi' để bắt đầu.")
                else:
                    self.lbl_stats.setText("Chế độ 3 (Toàn trình): Chọn File Excel tài khoản + Thư mục Excel kê khai rồi bấm '2. Chạy Toàn trình'.")

        self._collect_config()

    def _set_hierarchy_levels(self, levels: int, emit_log: bool = True) -> None:
        if self._is_busy:
            self.btn_tier_3.setChecked(self._hierarchy_levels == 3)
            self.btn_tier_2.setChecked(self._hierarchy_levels != 3)
            return
        levels = 3 if int(levels) == 3 else 2
        changed = (levels != self._hierarchy_levels)
        self._hierarchy_levels = levels
        self.btn_tier_3.setChecked(levels == 3)
        self.btn_tier_2.setChecked(levels == 2)

        show_upper_input = (levels == 3) and self._current_mode in (AppMode.ACCOUNT_SETUP, AppMode.FULL_PIPELINE)
        self.lbl_upper_sec.setVisible(show_upper_input)
        self.ed_upper_secretary.setVisible(show_upper_input)

        self._collect_config()
        mode_txt = (
            "3 CẤP (2 TK Bí thư: Cấp trên trả về + Cấp dưới trả/duyệt/đóng gói + 1 TK Nhập liệu, file .txt 4 dòng)"
            if levels == 3
            else "2 CẤP (1 TK Bí thư + 1 TK Nhập liệu, file .txt 3 dòng)"
        )
        if emit_log and changed:
            self.bridge.log_signal.emit("INFO", f"[Cấu hình] Đã chuyển sang chế độ: {mode_txt}.")
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            self._reload_account_excel_table()
        elif changed and self._validated_units:
            # Invalidate cached pre-validated units so 3-line vs 4-line validation is always enforced!
            self._validated_units.clear()
            self._preview_issues.clear()
            self._update_queue_selection_buttons()
            self.lbl_stats.setText(
                f"Đã đổi sang {mode_txt}. Bấm '1. Xem trước & Kiểm tra hàng đợi' để xác nhận lại đầu vào."
            )

    def _pick_dir(self, line_edit: QLineEdit, title: str) -> None:
        chosen = QFileDialog.getExistingDirectory(self, title, line_edit.text() or str(get_app_base_dir()))
        if chosen:
            line_edit.setText(chosen)

    def _pick_exe(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Chọn vtvl-desktop.exe", self.ed_desktop_exe.text(), "Executable (*.exe)"
        )
        if chosen:
            self.ed_desktop_exe.setText(chosen)

    def _pick_account_excel(self) -> None:
        cur = self.ed_acc_excel.text().strip()
        initial = str(Path(cur).parent) if cur else str(get_app_base_dir())
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Chọn file Excel danh sách tài khoản (.xlsx)", initial, "Excel Workbook (*.xlsx)"
        )
        if chosen:
            self.ed_acc_excel.setText(chosen)
            self._collect_config()
            if self._current_mode == AppMode.ACCOUNT_SETUP:
                self._reload_account_excel_table()

    def _on_create_template_xlsx(self) -> None:
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "Lưu file Excel tài khoản mẫu (.xlsx)",
            str(get_app_base_dir() / "VTVL_TaiKhoan_Mau.xlsx"),
            "Excel Workbook (*.xlsx)",
        )
        if not save_path:
            return
        try:
            dest = create_account_template_xlsx(save_path)
            self.ed_acc_excel.setText(str(dest))
            self._collect_config()
            self.bridge.log_signal.emit("INFO", f"[Excel mẫu] Đã tạo file Excel mẫu gọn chuẩn tại: {dest}")
            ans = QMessageBox.question(
                self,
                "Đã tạo file Excel mẫu",
                f"Đã tạo thành công file Excel mẫu tại:\n{dest}\n\nBạn có muốn mở file để điền danh sách đơn vị ngay không?\n"
                f"(Nhớ đóng file trong Excel trước khi bấm Chạy trên tool.)",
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

    def _load_config_into_ui(self) -> None:
        base_dir = get_app_base_dir()
        self.ed_data_dir.setText(self.config.data_root_dir or str(base_dir / "DU_LIEU"))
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
        self.ed_upper_secretary.setText(getattr(self.config, "upper_secretary_line", "") or "")
        self.chk_chrome.setChecked(self.config.use_installed_chrome)
        self.chk_headless.setChecked(self.config.headless_web)
        self.chk_continue_on_error.setChecked(self.config.continue_on_unit_error)

        self.ed_acc_excel.setText(self.config.account_excel_path)
        self.ed_excel_src_dir.setText(self.config.excel_source_dir)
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
            use_secretary_account=True,
            hierarchy_levels=self._hierarchy_levels,
            upper_secretary_line=self.ed_upper_secretary.text().strip(),
            app_mode=self._current_mode.value,
            account_excel_path=self.ed_acc_excel.text().strip(),
            excel_source_dir=self.ed_excel_src_dir.text().strip(),
            filter_ward=self.ed_filter_ward.text().strip(),
            retry_failed_accounts=self.chk_acc_retry.isChecked(),
            dry_run_accounts=self.chk_acc_dryrun.isChecked(),
            must_change_reset=self.chk_must_change_reset.isChecked(),
            admin_cdp_url=f"http://127.0.0.1:{cdp_port}",
        )
        self.config = cfg
        save_config(cfg)
        return cfg

    def _append_log(self, level: str, message: str) -> None:
        self.log_box.appendPlainText(message)

    def _init_managers(self) -> None:
        cfg = self._collect_config()
        self._report_manager = ReportManager(cfg.report_root_dir)
        self._state_manager = StateManager(self._report_manager.state_file)
        self._queue_manager = QueueManager(
            cfg.data_root_dir,
            cfg.period_label,
            self._state_manager,
            stability_seconds=cfg.folder_stability_sec,
            hierarchy_levels=cfg.hierarchy_levels,
        )

    # ------------------------------------------------------------------
    # MODE 1: Account Excel Preview, Temp Pwd + Password Change, Utilities
    # ------------------------------------------------------------------
    def _require_valid_account_excel(self) -> Optional[str]:
        p = self.ed_acc_excel.text().strip()
        if not p or not Path(p).exists():
            QMessageBox.warning(
                self,
                "Chưa chọn file Excel tài khoản",
                "Vui lòng chọn file Excel tài khoản (.xlsx) hoặc bấm 'Tạo Excel mẫu' trước.",
            )
            return None
        return p

    def _on_preview_account_excel(self) -> None:
        if not self._require_valid_account_excel():
            return
        self._collect_config()
        self._reload_account_excel_table()

    def _reload_account_excel_table(self) -> None:
        if self._current_mode != AppMode.ACCOUNT_SETUP:
            return
        excel_path = self.ed_acc_excel.text().strip()
        if not excel_path or not Path(excel_path).exists():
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
                bg = QColor("#FCE4D6")
            elif kk_ok and bt_ok:
                bg = QColor("#E2EFDA")
            elif r.kekhai_password or r.pheduyet_password:
                bg = QColor("#FFF2CC")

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
        self.lbl_stats.setText(
            f"Sheet '{sheet_name}' | Tổng dòng: {total} | Đổi MK ĐV xong: {kk_done}/{total} | "
            f"Đổi MK BT xong: {bt_done}/{total} | Lỗi/Cảnh báo: {err_cnt}"
        )

    def _on_run_mode1_account_setup(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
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
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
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
        self.lbl_stats.setText("Đang tự dò tên tài khoản (F / K) từ /nguoi-dung...")

        def _worker():
            try:
                res = self._account_engine.run_resolve_accounts(
                    excel_path=excel_path,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    dry_run=cfg.dry_run_accounts,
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
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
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
        self.lbl_stats.setText("Đang tra cứu Mã cơ quan từ Cây tổ chức (/to-chuc)...")

        def _worker():
            try:
                counts = self._account_engine.run_fetch_org_codes(
                    excel_path=excel_path,
                    filter_ward=cfg.filter_ward,
                    dry_run=cfg.dry_run_accounts,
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
    # Unordered Excel Matcher & Materializer (Modes 1 & 3)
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
                self,
                "Chưa chọn thư mục Excel kê khai",
                "Vui lòng chọn thư mục chứa các file Excel kê khai lộn xộn trước khi ghép đối soát.",
            )
            return

        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._set_controls_running(True)
        self.lbl_stats.setText("Đang đối soát Mã hồ sơ và ghép file Excel kê khai vào DU_LIEU...")

        def _worker():
            try:
                report = reconcile_accounts_with_excels(
                    account_excel_path=excel_path,
                    excel_source_dir=src_dir,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    logger=logger,
                )
                if report.matched:
                    materialize_du_lieu(
                        report,
                        cfg.data_root_dir,
                        logger=logger,
                        hierarchy_levels=cfg.hierarchy_levels,
                        upper_secretary_line=cfg.upper_secretary_line,
                    )
                report_xlsx = Path(cfg.report_root_dir) / "doi_soat_ghep_file.xlsx"
                export_match_report_xlsx(report, report_xlsx)
                self.bridge.match_done_signal.emit(report, str(report_xlsx))
            except Exception as exc:
                logger.exception("Lỗi ghép đối soát Excel: %s", exc)
                self.bridge.match_done_signal.emit(None, str(exc))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_match_done(self, report: Optional[MatchReport], info: str) -> None:
        self._set_controls_running(False)
        if report is None:
            QMessageBox.critical(self, "Lỗi ghép đối soát Excel", info)
            return
        self._last_match_report = report

        details = [f"Tổng quan đối soát: {report.summary_text}", f"Báo cáo chi tiết lưu tại: {info}"]
        if report.missing_excel:
            preview = ", ".join(x.doc_code for x in report.missing_excel[:8])
            details.append(f"\n• Thiếu file Excel ({len(report.missing_excel)}): {preview}")
        if report.duplicate_excel:
            preview = ", ".join(x.doc_code for x in report.duplicate_excel[:8])
            details.append(f"\n• Trùng ≥2 file Excel ({len(report.duplicate_excel)}): {preview}")
        if report.missing_doc_code or report.missing_credentials:
            details.append(
                f"\n• Thiếu Mã hồ sơ ({len(report.missing_doc_code)}) / Thiếu TK-MK ({len(report.missing_credentials)})"
            )
        if report.extra_excel or report.no_code_excel:
            details.append(
                f"\n• File Excel dư ({len(report.extra_excel)}) / Không có mã trong tên file ({len(report.no_code_excel)})"
            )

        QMessageBox.information(self, "Kết quả ghép & đối soát Excel → DU_LIEU", "\n".join(details))
        if self._current_mode in (AppMode.DATA_ENTRY, AppMode.FULL_PIPELINE) and report.matched:
            self._on_preview_queue()

    # ------------------------------------------------------------------
    # MODE 3: Toàn trình (Pha 1 -> Pha 2 -> Ghép -> Pha 3 Nhập liệu)
    # ------------------------------------------------------------------
    def _on_run_mode3_full_pipeline(self) -> None:
        if self._is_busy:
            return
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        src_dir = self.ed_excel_src_dir.text().strip()
        if not src_dir or not Path(src_dir).exists():
            QMessageBox.warning(
                self,
                "Thiếu thư mục Excel kê khai",
                "Chế độ Toàn trình cần chọn cả File Excel tài khoản VÀ Thư mục chứa các file Excel kê khai lộn xộn.",
            )
            return

        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers()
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
            on_engine_stopped=None,  # Managed by full-pipeline wrapper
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
                # ---- PHASE 1 & 2: Account Setup ----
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
                        False,
                        f"Toàn trình dừng ở Pha 1–2: {acc_summary.error_message}\n{acc_summary.summary_text}",
                    )
                    return

                if cfg.dry_run_accounts:
                    self.bridge.finished_signal.emit(
                        True,
                        f"[DRY-RUN] Đã chạy thử xong Pha 1–2 (không chạy Nhập liệu thật).\n{acc_summary.summary_text}",
                    )
                    return

                # ---- PHASE 2.5: Match unordered Excels & materialize DU_LIEU (PA1) ----
                self.bridge.status_label_signal.emit("Toàn trình: Đang đối soát & ghép file Excel kê khai vào DU_LIEU...")
                report = reconcile_accounts_with_excels(
                    account_excel_path=excel_path,
                    excel_source_dir=src_dir,
                    use_secretary=cfg.use_secretary_account,
                    filter_ward=cfg.filter_ward,
                    logger=logger,
                )
                report_xlsx = Path(cfg.report_root_dir) / "doi_soat_ghep_file.xlsx"
                export_match_report_xlsx(report, report_xlsx)
                logger.info("[Toàn trình] Kết quả đối soát: %s (chi tiết: %s)", report.summary_text, report_xlsx.name)

                if not report.matched:
                    self.bridge.finished_signal.emit(
                        False,
                        f"Pha 1–2 xong ({acc_summary.summary_text}), nhưng KHÔNG có đơn vị nào khớp file Excel để chạy Nhập liệu!\n"
                        f"Chi tiết đối soát: {report.summary_text}\nXem báo cáo tại: {report_xlsx}",
                    )
                    return

                materialized_folders = materialize_du_lieu(
                    report,
                    cfg.data_root_dir,
                    logger=logger,
                    hierarchy_levels=cfg.hierarchy_levels,
                    upper_secretary_line=cfg.upper_secretary_line,
                )
                matched_folder_names = {p.name for p in materialized_folders}

                # ---- PHASE 3: Validate & run VTVL declaration workflow sequentially ----
                self.bridge.status_label_signal.emit(
                    f"Toàn trình — Pha 3: Đang chạy Nhập liệu tuần tự cho {len(materialized_folders)} đơn vị khớp..."
                )
                all_valid, val_issues = validate_all_folders(
                    cfg.data_root_dir,
                    expected_period=cfg.period_label,
                    hierarchy_levels=cfg.hierarchy_levels,
                )
                # Filter to the folders materialized in this batch (while keeping dynamic new folders watched!)
                batch_units = [u for u in all_valid if u.folder_name in matched_folder_names]
                if not batch_units:
                    issue_txt = "; ".join(f"[{i.folder_name}] {i.message}" for i in val_issues[:5])
                    self.bridge.finished_signal.emit(
                        False,
                        f"Các thư mục ghép ra chưa đạt kiểm tra đầu vào: {issue_txt}",
                    )
                    return

                for u in batch_units:
                    self._state_manager.ensure_unit(u)
                self._validated_units = batch_units
                self.bridge.queue_signal.emit()

                ok_p3 = self._engine.run_all(
                    prevalidated_units=batch_units,
                    auto_watch_new_folders=True,
                )
                summary_msg = (
                    f"Hoàn tất Toàn trình!\n"
                    f"- Pha 1–2: {acc_summary.summary_text}\n"
                    f"- Đối soát ghép file: {report.summary_text}\n"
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
    # MODE 2: Existing VTVL Data-Entry Workflow (100% of v1.1.1 preserved)
    # ------------------------------------------------------------------
    def _on_preview_queue(self) -> None:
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
        self.lbl_stats.setText("Đang quét và kiểm tra toàn bộ thư mục DU_LIEU... Vui lòng chờ...")

        def _worker():
            try:
                mode_lbl = (
                    "3 cấp — 4 dòng (TK Bí thư Cấp trên + TK Bí thư Cấp dưới + TK Nhập liệu + Mã ĐV)"
                    if cfg.hierarchy_levels == 3
                    else "2 cấp — 3 dòng (TK Bí thư + TK Nhập liệu + Mã ĐV)"
                )
                logger.info(f"Đang quét và kiểm tra toàn bộ thư mục con tại: {cfg.data_root_dir} [Chế độ: {mode_lbl}]")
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
                error_message=f"Có {len(issues)} thư mục lỗi đầu vào trước khi bắt đầu.",
                detail={"issues": [i.__dict__ for i in issues]},
            )
            detail_lines = "\n".join(f"- [{i.folder_name}] {i.message}" for i in issues[:12])
            if len(issues) > 12:
                detail_lines += f"\n... và {len(issues) - 12} lỗi khác (xem thư mục BAO_CAO/loi)."

            if self.chk_continue_on_error.isChecked() and len(valid_units) > 0:
                self.btn_start.setEnabled(True)
                QMessageBox.warning(
                    self,
                    "Có thư mục lỗi đầu vào — Vẫn có thể chạy các đơn vị hợp lệ",
                    f"Phát hiện {len(issues)} thư mục lỗi (sẽ được bỏ qua) và {len(valid_units)} đơn vị hợp lệ sẵn sàng chạy:\n\n"
                    f"{detail_lines}\n\nBạn có thể bấm '2. Bắt đầu / Tiếp tục chạy' để xử lý {len(valid_units)} đơn vị hợp lệ.",
                )
            else:
                self.btn_start.setEnabled(False)
                QMessageBox.critical(
                    self,
                    "Lỗi kiểm tra đầu vào — Không thể bắt đầu",
                    f"Phát hiện {len(issues)} lỗi trong thư mục DU_LIEU. Tool dừng trước khi bắt đầu:\n\n{detail_lines}",
                )
            return

        self.btn_start.setEnabled(len(valid_units) > 0)
        if valid_units:
            self.bridge.log_signal.emit(
                "INFO", f"Kiểm tra đầu vào ĐẠT 100%: {len(valid_units)} đơn vị hợp lệ sẵn sàng trong hàng đợi."
            )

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
            vals = [
                str(row_idx + 1),
                iss.folder_name,
                "(Lỗi đầu vào)",
                "",
                "",
                "",
                "Kiểm tra đầu vào",
                "LỖI — DỪNG",
                "",
                "",
                iss.message,
            ]
            self._fill_row(row_idx, vals, QColor("#FCE4D6"))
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
                    bg = QColor("#E2EFDA")
                elif st.overall_status == UnitStatus.FAILED.value:
                    failed_cnt += 1
                    bg = QColor("#FCE4D6")
                elif st.overall_status == UnitStatus.IN_PROGRESS.value:
                    bg = QColor("#FFF2CC")

            vals = [
                str(row_idx + 1),
                u.folder_name,
                u.unit_code,
                u.excel_meta.unit_name,
                u.excel_meta.file_name,
                u.excel_meta.period_text,
                step_lbl,
                status_lbl,
                receipt,
                pkg,
                err,
            ]
            self._fill_row(row_idx, vals, bg)
            row_idx += 1

        pct = int((completed_cnt / max(1, len(valid_units))) * 100) if valid_units else 0
        self.progress.setValue(pct)
        self.lbl_stats.setText(
            f"Tổng hợp lệ: {len(valid_units)} | Hoàn thành: {completed_cnt} | "
            f"Còn lại: {len(valid_units) - completed_cnt} | Lỗi: {failed_cnt}"
        )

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
                bg = QColor("#E2EFDA")
            elif st.overall_status == UnitStatus.FAILED.value:
                failed_cnt += 1
                bg = QColor("#FCE4D6")
            elif st.overall_status == UnitStatus.IN_PROGRESS.value:
                in_prog_cnt += 1
                bg = QColor("#FFF2CC")

            vals = [
                str(idx + 1),
                st.folder_name,
                st.unit_code,
                st.unit_name,
                st.excel_file,
                st.excel_period,
                step_lbl,
                STATUS_VN.get(st.overall_status, st.overall_status),
                st.receipt_number,
                st.status_package,
                st.error_message,
            ]
            self._fill_row(idx, vals, bg)

        total = len(states)
        self.progress.setValue(int((completed_cnt / max(1, total)) * 100))
        self.lbl_stats.setText(
            f"Tổng: {total} | Hoàn thành: {completed_cnt} | Đang chạy: {in_prog_cnt} | "
            f"Chờ: {max(0, total - completed_cnt - failed_cnt - in_prog_cnt)} | Lỗi: {failed_cnt}"
        )

    def _on_unit_state_updated(self, _st: UnitState) -> None:
        self._refresh_table_from_state()

    def _on_start_run(self) -> None:
        if self._is_busy:
            return
        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers()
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
                "auto_watch_new_folders": True,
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
            fn = fn_item.text().strip() if fn_item else ""
            code = code_item.text().strip() if code_item else ""
            result.append((r, fn, code))
        return result

    def _on_run_selected(self) -> None:
        if self._is_busy:
            return
        selected = self._get_selected_row_keys()
        if not selected:
            QMessageBox.information(
                self,
                "Chưa chọn đơn vị",
                "Hãy bấm chọn 1 hoặc nhiều dòng trên bảng hàng đợi (giữ Ctrl hoặc Shift để chọn nhiều) trước khi bấm 'Chạy đơn vị đang chọn'.",
            )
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
            QMessageBox.warning(
                self,
                "Không có đơn vị hợp lệ",
                "Các dòng bạn chọn đều đang lỗi đầu vào (hoặc chưa quét hàng đợi). Hãy kiểm tra hàng đợi trước.",
            )
            return

        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers()
        assert self._report_manager and self._state_manager and self._queue_manager

        if cfg.hierarchy_levels == 3:
            start_modes = [
                ("Tự động tiếp tục từ bước dở dang (Mặc định — 3 cấp)", None),
                ("Bước 1: Chạy lại từ đầu (2A Cấp trên → 2B Cấp dưới → App → Duyệt & Đóng gói Cấp dưới)", WorkflowStep.STEP_1_VALIDATE),
                ("Bước 2A: Trả hồ sơ trên Web (Bí thư Cấp trên / Tỉnh)", WorkflowStep.STEP_2A_WEB_UPPER_RETURN),
                ("Bước 2B: Trả hồ sơ trên Web (Bí thư Cấp dưới / Xã — Cấp trên đã trả sẵn)", WorkflowStep.STEP_2_WEB_RETURN),
                ("Bước 3: Đăng nhập & Đồng bộ Desktop App (đã tự trả hồ sơ cả 2 cấp Web)", WorkflowStep.STEP_3_DESKTOP_LOGIN),
                ("Bước 5: Xóa dữ liệu cũ → Nhập Excel → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_5_DESKTOP_DELETE),
                ("Bước 6: Nhập file Excel → Kiểm tra → Nộp → Duyệt → Đóng gói (đã tự xóa dữ liệu cũ)", WorkflowStep.STEP_6_DESKTOP_IMPORT),
                ("Bước 7: Kiểm tra dữ liệu → Nộp → Duyệt → Đóng gói (đã tự nhập Excel)", WorkflowStep.STEP_7_DESKTOP_VERIFY),
                ("Bước 8: Giao nộp hồ sơ → Duyệt → Đóng gói (đã tự kiểm tra)", WorkflowStep.STEP_8_DESKTOP_SUBMIT),
                ("Bước 9: Phê duyệt trên Web (Bí thư Cấp dưới) → Đóng gói (đã tự giao nộp xong trên App)", WorkflowStep.STEP_9_WEB_APPROVE),
                ("Bước 10: Chỉ kiểm tra đủ đơn vị & Đóng gói gửi Cấp trên (đã tự phê duyệt)", WorkflowStep.STEP_10_WEB_PACKAGE),
            ]
        else:
            start_modes = [
                ("Tự động tiếp tục từ bước dở dang (Mặc định — 2 cấp)", None),
                ("Bước 1: Chạy lại từ đầu (làm mới toàn bộ)", WorkflowStep.STEP_1_VALIDATE),
                ("Bước 2: Trả hồ sơ trên Web (Bí thư)", WorkflowStep.STEP_2_WEB_RETURN),
                ("Bước 3: Đăng nhập & Đồng bộ Desktop App (đã tự trả hồ sơ Web)", WorkflowStep.STEP_3_DESKTOP_LOGIN),
                ("Bước 5: Xóa dữ liệu cũ → Nhập Excel → Nộp → Duyệt → Đóng gói", WorkflowStep.STEP_5_DESKTOP_DELETE),
                ("Bước 6: Nhập file Excel → Kiểm tra → Nộp → Duyệt → Đóng gói (đã tự xóa dữ liệu cũ)", WorkflowStep.STEP_6_DESKTOP_IMPORT),
                ("Bước 7: Kiểm tra dữ liệu → Nộp → Duyệt → Đóng gói (đã tự nhập Excel)", WorkflowStep.STEP_7_DESKTOP_VERIFY),
                ("Bước 8: Giao nộp hồ sơ → Duyệt → Đóng gói (đã tự kiểm tra)", WorkflowStep.STEP_8_DESKTOP_SUBMIT),
                ("Bước 9: Phê duyệt trên Web → Đóng gói (đã tự giao nộp xong trên App)", WorkflowStep.STEP_9_WEB_APPROVE),
                ("Bước 10: Chỉ kiểm tra đủ đơn vị & Đóng gói (đã tự phê duyệt)", WorkflowStep.STEP_10_WEB_PACKAGE),
            ]
        labels = [m[0] for m in start_modes]
        unit_preview = ", ".join(f"{u.folder_name} ({u.unit_code})" for u in chosen[:4])
        if len(chosen) > 4:
            unit_preview += f" ... (+{len(chosen) - 4})"
        choice_lbl, ok_pick = QInputDialog.getItem(
            self,
            "Chọn bước bắt đầu cho đơn vị đang chọn",
            f"Đã chọn {len(chosen)} đơn vị: {unit_preview}\n"
            f"Chọn chế độ chạy (nếu bạn đã thao tác tay dở một số bước, chọn đúng bước muốn tool làm tiếp):",
            labels,
            0,
            False,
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
                    f"Có {len(already_done)} đơn vị bạn chọn đã ở trạng thái HOÀN THÀNH ({names}).\n\n"
                    f"Bạn có muốn chạy lại từ đầu (Bước 1) cho các đơn vị này không?\n"
                    f"- Chọn Yes: chạy lại từ đầu.\n- Chọn No: bỏ qua các đơn vị đã hoàn thành.",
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
            logger.warning(f"Bỏ qua {len(skipped_invalid)} dòng lỗi không hợp lệ: {', '.join(skipped_invalid)}")
        step_note = f"từ {chosen_start_step.value}" if chosen_start_step else "tự động từ bước dở dang"
        logger.info(
            f"[Chạy riêng] Người dùng chọn chạy riêng {len(chosen)} đơn vị ({step_note}): "
            + ", ".join(f"{u.folder_name} ({u.unit_code})" for u in chosen)
        )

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
            QMessageBox.information(
                self,
                "Chưa chọn đơn vị",
                "Hãy bấm chọn 1 hoặc nhiều dòng trên bảng (giữ Ctrl hoặc Shift) để xóa khỏi hàng đợi.",
            )
            return

        preview = ", ".join(fn or code for _r, fn, code in selected[:6])
        if len(selected) > 6:
            preview += f" ... (+{len(selected) - 6})"

        ans = QMessageBox.question(
            self,
            "Xóa đơn vị khỏi hàng đợi",
            f"Bạn muốn xóa {len(selected)} đơn vị đang chọn khỏi hàng đợi chạy?\n({preview})\n\n"
            f"Lưu ý: Chỉ xóa khỏi danh sách chạy & bảng trạng thái hiện tại; "
            f"KHÔNG xóa thư mục hoặc file Excel gốc trong DU_LIEU.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return

        remove_folders = {fn for _r, fn, _code in selected if fn}
        remove_codes = {code for _r, _fn, code in selected if code and code != "(Lỗi đầu vào)"}

        self._excluded_folders.update(remove_folders)
        self._validated_units = [
            u for u in self._validated_units
            if u.folder_name not in remove_folders and u.unit_code not in remove_codes
        ]
        self._preview_issues = [
            iss for iss in self._preview_issues
            if iss.folder_name not in remove_folders
        ]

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
        self.bridge.log_signal.emit(
            "INFO",
            f"[Hàng đợi] Đã xóa {len(selected)} đơn vị khỏi hàng đợi chạy ({preview}). Thư mục gốc trong DU_LIEU vẫn được giữ nguyên.",
        )

    def _on_manual_rescan(self) -> None:
        if self._queue_manager is None:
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
            QMessageBox.warning(
                self,
                "Thư mục mới có lỗi",
                "\n".join(f"- [{i.folder_name}] {i.message}" for i in issues),
            )
        elif added:
            self._refresh_table_from_state()
            QMessageBox.information(
                self,
                "Đã bổ sung hàng đợi",
                f"Đã thêm {len(added)} đơn vị mới vào cuối hàng đợi.",
            )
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
        for b in self._mode_buttons.values():
            b.setEnabled(en)
        self.btn_tier_2.setEnabled(en)
        self.btn_tier_3.setEnabled(en)
        self.ed_upper_secretary.setEnabled(en)
        self.btn_m1_reload.setEnabled(en)
        self.btn_m1_run.setEnabled(en)
        self.btn_m1_resolve.setEnabled(en)
        self.btn_m1_org.setEnabled(en)
        self.btn_match_now.setEnabled(en)
        self.btn_m3_preview.setEnabled(en)
        self.btn_m3_run_full.setEnabled(en)
        self.btn_preview.setEnabled(en)
        self.btn_rescan.setEnabled(en)
        self.btn_health.setEnabled(en)
        self.btn_update.setEnabled(en)
        self.btn_stop.setEnabled(running)
        self._update_queue_selection_buttons()

    def _on_health_check(self) -> None:
        cfg = self._collect_config()
        if self._validated_units and self._validated_data_root and self._validated_data_root != cfg.data_root_dir:
            self._validated_units = []
            self._excluded_folders.clear()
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
                logger.info("[Kiểm tra kết nối] Đang mở cổng Web https://kekhaivtvl.dcs.vn/ ...")
                w_info = web_drv.inspect_diagnostics()
                msgs.append(f"Web OK: {w_info['url']}\nTitle: {w_info['title']} | Login form: {w_info['has_login_form']}")
            except Exception as exc:
                msgs.append(f"Web LỖI: {exc}")
            finally:
                web_drv.close()

            try:
                logger.info("[Kiểm tra kết nối] Đang kết nối Windows UIA tới Kê khai VTVL...")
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
        path = Path(self.ed_report_dir.text().strip())
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(str(path))

    # ------------------------------------------------------------------
    # GitHub Releases Auto-Updater
    # ------------------------------------------------------------------
    def _on_check_update(self) -> None:
        if self._is_busy:
            return
        self.btn_update.setEnabled(False)
        self.lbl_stats.setText(f"Đang kiểm tra bản cập nhật mới từ GitHub (hiện tại: v{APP_VERSION})...")

        def _worker():
            try:
                rel = check_latest_release()
                self.bridge.update_check_done_signal.emit(rel, "")
            except Exception as exc:
                self.bridge.update_check_done_signal.emit(None, str(exc))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_check_done(self, release: Optional[ReleaseInfo], err: str) -> None:
        self.btn_update.setEnabled(True)
        if err or release is None:
            self.lbl_stats.setText("Kiểm tra cập nhật không thành công.")
            QMessageBox.warning(self, "Kiểm tra cập nhật", err or "Không đọc được thông tin bản phát hành.")
            return

        if not is_newer_version(release.version, APP_VERSION):
            self.lbl_stats.setText(f"Đang dùng phiên bản mới nhất (v{APP_VERSION}).")
            QMessageBox.information(
                self,
                "Đã là bản mới nhất",
                f"Bạn đang sử dụng phiên bản mới nhất: v{APP_VERSION} (bản trên GitHub: {release.tag_name}).",
            )
            return

        size_txt = (
            f" ({release.portable_zip_size / (1024 * 1024):.1f} MB)"
            if release.portable_zip_size > 0
            else ""
        )
        notes_preview = (release.notes[:800] + ("..." if len(release.notes) > 800 else "")) if release.notes else "(Không có ghi chú)"
        ans = QMessageBox.question(
            self,
            f"Có bản cập nhật mới {release.tag_name}",
            f"Phiên bản hiện tại: v{APP_VERSION}\n"
            f"Phiên bản mới nhất: {release.tag_name}{size_txt}\n\n"
            f"Nội dung cập nhật:\n{notes_preview}\n\n"
            f"Bạn có muốn tải và tự động cập nhật ngay không?\n"
            f"(Thư mục DU_LIEU, BAO_CAO và cấu hình config.json của bạn sẽ được giữ nguyên 100%.)",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            self.lbl_stats.setText(f"Có bản cập nhật mới {release.tag_name} (chưa cài đặt).")
            return

        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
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
            self._set_controls_running(False)
            self.lbl_stats.setText("Tải bản cập nhật thất bại.")
            QMessageBox.critical(self, "Lỗi cập nhật phần mềm", err or "Không thể tải gói cập nhật.")
            return

        try:
            self.lbl_stats.setText("Đang cài đặt bản cập nhật (giữ nguyên DU_LIEU, BAO_CAO, config.json)...")
            launch_self_update_and_exit_script(payload_root, is_frozen=is_frozen)
        except Exception as exc:
            self._set_controls_running(False)
            QMessageBox.critical(self, "Lỗi cài đặt cập nhật", str(exc))
            return

        if is_frozen:
            QMessageBox.information(
                self,
                "Đang hoàn tất cập nhật",
                "Đã tải xong bản cập nhật mới! Tool sẽ tự đóng trong giây lát để cập nhật và tự mở lại phiên bản mới.",
            )
            QApplication.instance().quit()
        else:
            self._set_controls_running(False)
            QMessageBox.information(
                self,
                "Cập nhật mã nguồn thành công",
                "Đã cập nhật xong mã nguồn mới nhất (giữ nguyên DU_LIEU, BAO_CAO và config.json).\n"
                "Vui lòng tắt và mở lại tool để áp dụng phiên bản mới!",
            )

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
    app = QApplication([])
    app.setStyle("Fusion")
    win = MainWindow()
    win.show()
    app.exec()
