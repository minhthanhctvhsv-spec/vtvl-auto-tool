"""PySide6 Windows GUI for VTVL Auto Tool v2.2.0 (3 unified modes, 2/3-tier, modern UX & safe auto-updater)."""
from __future__ import annotations

import ctypes
import os
import sys
import threading
from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import QObject, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QColor, QFont, QIcon, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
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
    QMenu,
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
    get_asset_path,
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
from .validator import parse_credentials_line, resolve_data_root, validate_all_folders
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
    preview_excel_done_signal = Signal(object, object, object, str, str, object)
    health_done_signal = Signal(str)
    rescan_done_signal = Signal(object, object)
    update_check_done_signal = Signal(object, str)
    update_progress_signal = Signal(int, int)
    update_download_done_signal = Signal(object, bool, str)
    # v2.0.0 Mode 1 / Mode 3 signals
    account_table_refresh_signal = Signal()
    account_op_done_signal = Signal(bool, str)
    match_done_signal = Signal(object, str, object, object, object)
    mode3_batch_ready_signal = Signal(object, str, object)
    status_label_signal = Signal(str)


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
        self._updating_now = False
        self._current_mode: AppMode = AppMode.DATA_ENTRY
        self._data_entry_source: str = "FOLDER"  # "FOLDER" (DU_LIEU chuẩn) or "EXCEL" (Excel TK/MK + folder kê khai)
        self._hierarchy_levels: int = 2
        self._last_match_report: Optional[MatchReport] = None

        self._apply_modern_theme()
        self._build_ui()
        self._load_config_into_ui()

        # Emergency stop global hotkey Ctrl+Shift+Q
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

    def _apply_modern_theme(self) -> None:
        self.setStyleSheet(
            """
            QMainWindow {
                background-color: #FFFFFF;
            }
            QWidget {
                font-family: 'Segoe UI', 'Arial', sans-serif;
                font-size: 9.5pt;
                color: #1F2937;
            }
            QFrame#topBarFrame {
                background-color: #FFFFFF;
                border: 1px solid #EAECEF;
                border-radius: 9px;
            }
            QFrame#guideBanner {
                background-color: #FFFFFF;
                border: 1px solid #EAECEF;
                border-left: 3.5px solid #F4B3CE;
                border-radius: 6px;
            }
            QFrame#modePill, QFrame#tierPill {
                background-color: #F9FAFB;
                border: 1px solid #E5E7EB;
                border-radius: 7px;
            }
            QFrame#m2SourceBar {
                background-color: #FFFFFF;
                border: 1px solid #EAECEF;
                border-radius: 7px;
            }
            QFrame#tableCard, QFrame#logCard {
                background-color: #FFFFFF;
                border: 1px solid #EAECEF;
                border-radius: 8px;
            }
            QGroupBox {
                background-color: #FFFFFF;
                border: 1px solid #EAECEF;
                border-radius: 8px;
                margin-top: 9px;
                padding: 10px 10px 8px 10px;
                font-weight: bold;
                color: #1F2937;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                left: 12px;
                padding: 0 6px;
                background-color: #FFFFFF;
                color: #1F2937;
            }
            QLineEdit, QSpinBox, QComboBox {
                background-color: #FFFFFF;
                border: 1px solid #DCDFE6;
                border-radius: 5px;
                padding: 4px 8px;
                min-height: 20px;
                color: #1F2937;
            }
            QLineEdit:focus, QSpinBox:focus, QComboBox:focus {
                border: 1.5px solid #F0A3C2;
                background-color: #FFFFFF;
            }
            QLineEdit:disabled, QSpinBox:disabled, QComboBox:disabled {
                background-color: #F9FAFB;
                color: #9CA3AF;
            }
            QPushButton {
                background-color: #FFF6FA;
                border: 1px solid #F3D1DF;
                border-radius: 6px;
                padding: 5px 11px;
                color: #5C223B;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #FCE8F1;
                border-color: #EEA9C6;
            }
            QPushButton:pressed {
                background-color: #FAD8E7;
            }
            QPushButton:disabled {
                background-color: #F9FAFB;
                color: #9CA3AF;
                border-color: #E5E7EB;
            }
            QCheckBox {
                spacing: 6px;
                color: #1F2937;
            }
            QProgressBar {
                border: 1px solid #E5E7EB;
                border-radius: 7px;
                background-color: #F9FAFB;
                text-align: center;
                font-weight: bold;
                color: #5C223B;
                min-height: 18px;
                max-height: 18px;
            }
            QProgressBar::chunk {
                background-color: #F7BED6;
                border-radius: 6px;
            }
            QTableWidget {
                background-color: #FFFFFF;
                alternate-background-color: #FAFAFB;
                border: none;
                gridline-color: #ECEEF2;
                selection-background-color: #FDECF3;
                selection-color: #1F2937;
            }
            QTableWidget::item {
                padding: 4px 6px;
            }
            QHeaderView::section {
                background-color: #F8F9FA;
                color: #1F2937;
                font-weight: bold;
                padding: 6px 6px;
                border: none;
                border-right: 1px solid #E5E7EB;
                border-bottom: 1px solid #E5E7EB;
            }
            QPlainTextEdit#liveLogBox {
                background-color: #FFFFFF;
                color: #374151;
                border: none;
                border-bottom-left-radius: 7px;
                border-bottom-right-radius: 7px;
                padding: 6px 8px;
            }
            QSplitter::handle {
                background-color: #EAECEF;
                height: 4px;
                border-radius: 2px;
            }
            """
        )

    def _is_work_active(self) -> bool:
        """Return True if ANY automation/account/update task is currently active."""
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

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(10, 8, 10, 10)
        root_layout.setSpacing(7)

        # ==== ROW 0: Brand Logo + Unified Mode Bar + Tier Selector + Safe Update ====
        top_bar = QFrame()
        top_bar.setObjectName("topBarFrame")
        top_lay = QHBoxLayout(top_bar)
        top_lay.setContentsMargins(10, 7, 10, 7)
        top_lay.setSpacing(10)

        # Brand badge with custom transparent logo
        brand_wrap = QWidget()
        brand_lay = QHBoxLayout(brand_wrap)
        brand_lay.setContentsMargins(0, 0, 4, 0)
        brand_lay.setSpacing(8)

        self.lbl_logo = QLabel()
        self.lbl_logo.setFixedSize(38, 38)
        self.lbl_logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo_path = get_asset_path("vtvl_logo.png")
        if logo_path.exists():
            pm = QPixmap(str(logo_path))
            if not pm.isNull():
                self.lbl_logo.setPixmap(
                    pm.scaled(38, 38, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
                )
        brand_lay.addWidget(self.lbl_logo)

        title_col = QVBoxLayout()
        title_col.setContentsMargins(0, 0, 0, 0)
        title_col.setSpacing(1)
        title_top = QHBoxLayout()
        title_top.setContentsMargins(0, 0, 0, 0)
        title_top.setSpacing(6)
        lbl_brand = QLabel("VTVL Auto Tool")
        lbl_brand.setStyleSheet("font-size: 11.5pt; font-weight: bold; color: #1F2937;")
        lbl_ver = QLabel(f"v{APP_VERSION}")
        lbl_ver.setStyleSheet(
            "background-color: #FCE8F1; color: #831843; font-size: 8pt; font-weight: bold; "
            "padding: 1px 6px; border-radius: 9px;"
        )
        title_top.addWidget(lbl_brand)
        title_top.addWidget(lbl_ver)
        title_top.addStretch()
        lbl_sub = QLabel("Tự động hóa kê khai VTVL")
        lbl_sub.setStyleSheet("font-size: 8pt; color: #6B7280;")
        title_col.addLayout(title_top)
        title_col.addWidget(lbl_sub)
        brand_lay.addLayout(title_col)
        top_lay.addWidget(brand_wrap)

        # Vertical hairline separator
        sep0 = QFrame()
        sep0.setFrameShape(QFrame.Shape.VLine)
        sep0.setStyleSheet("color: #EAECEF;")
        top_lay.addWidget(sep0)

        # Mode segmented selector
        mode_pill = QFrame()
        mode_pill.setObjectName("modePill")
        mode_pill_lay = QHBoxLayout(mode_pill)
        mode_pill_lay.setContentsMargins(6, 3, 4, 3)
        mode_pill_lay.setSpacing(4)

        lbl_mode = QLabel("Chế độ:")
        lbl_mode.setStyleSheet("font-weight: bold; color: #374151;")
        mode_pill_lay.addWidget(lbl_mode)

        self.mode_btn_group = QButtonGroup(self)
        self.mode_btn_group.setExclusive(True)
        self._mode_buttons: dict[AppMode, QPushButton] = {}
        mode_btn_style = (
            "QPushButton { padding: 5px 12px; font-weight: bold; border: 1px solid transparent; "
            "border-radius: 5px; background-color: transparent; color: #4B5563; } "
            "QPushButton:checked { background-color: #FCE4EE; color: #831843; border-color: #F4B6CE; } "
            "QPushButton:hover:!checked { background-color: #FFF4F8; color: #831843; }"
        )
        for m in (AppMode.ACCOUNT_SETUP, AppMode.DATA_ENTRY, AppMode.FULL_PIPELINE):
            btn = QPushButton(APP_MODE_LABELS[m].replace("&", "&&"))
            btn.setCheckable(True)
            btn.setStyleSheet(mode_btn_style)
            btn.clicked.connect(lambda _chk, mode=m: self._set_mode(mode))
            self.mode_btn_group.addButton(btn)
            self._mode_buttons[m] = btn
            mode_pill_lay.addWidget(btn)
        top_lay.addWidget(mode_pill)

        # Tier segmented selector (2 cấp vs 3 cấp)
        tier_pill = QFrame()
        tier_pill.setObjectName("tierPill")
        tier_pill_lay = QHBoxLayout(tier_pill)
        tier_pill_lay.setContentsMargins(8, 3, 4, 3)
        tier_pill_lay.setSpacing(4)

        lbl_tier = QLabel("Loại cấp:")
        lbl_tier.setStyleSheet("font-weight: bold; color: #374151;")
        tier_pill_lay.addWidget(lbl_tier)

        tier_btn_style = (
            "QPushButton { padding: 5px 10px; font-weight: bold; border: 1px solid transparent; "
            "border-radius: 5px; background-color: transparent; color: #4B5563; } "
            "QPushButton:checked { background-color: #FCE4EE; color: #831843; border-color: #F4B6CE; } "
            "QPushButton:hover:!checked { background-color: #FFF4F8; color: #831843; }"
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

        self.btn_update = QPushButton("↻ Cập nhật")
        self.btn_update.setToolTip(
            "Kiểm tra & tải bản cập nhật mới từ GitHub.\n"
            "An toàn tuyệt đối: chặn cập nhật khi đang chạy, tải xong sẽ TỰ TẮT phần mềm, cài bản mới rồi TỰ MỞ LẠI "
            "(giữ nguyên 100% DU_LIEU, BAO_CAO, config.json)."
        )
        self.btn_update.setStyleSheet(
            "QPushButton { background-color: #FCEBF2; color: #831843; font-weight: bold; padding: 6px 12px; border: 1px solid #F3C2D6; border-radius: 6px; } "
            "QPushButton:hover { background-color: #FADCE8; border-color: #EEA9C6; } "
            "QPushButton:disabled { background-color: #F9FAFB; color: #9CA3AF; border-color: #E5E7EB; }"
        )
        self.btn_update.clicked.connect(self._on_check_update)
        top_lay.addWidget(self.btn_update)

        root_layout.addWidget(top_bar)

        # ==== ROW 0.5: Contextual 1-line Quick Guide Banner ====
        guide_bar = QFrame()
        guide_bar.setObjectName("guideBanner")
        guide_lay = QHBoxLayout(guide_bar)
        guide_lay.setContentsMargins(10, 5, 10, 5)
        self.lbl_guide = QLabel("")
        self.lbl_guide.setStyleSheet("color: #374151; font-size: 9pt;")
        self.lbl_guide.setWordWrap(True)
        guide_lay.addWidget(self.lbl_guide)
        root_layout.addWidget(guide_bar)

        # ==== ROW 0.75: Mode 2 Input Source Switch (Thư mục chuẩn vs Excel TK/MK + Thư mục kê khai) ====
        self.m2_source_bar = QFrame()
        self.m2_source_bar.setObjectName("m2SourceBar")
        src_lay = QHBoxLayout(self.m2_source_bar)
        src_lay.setContentsMargins(10, 5, 10, 5)
        src_lay.setSpacing(8)

        lbl_src = QLabel("Nguồn đầu vào Nhập liệu:")
        lbl_src.setStyleSheet("font-weight: bold; color: #1F2937;")
        src_lay.addWidget(lbl_src)

        src_btn_style = (
            "QPushButton { padding: 4px 12px; font-weight: bold; border: 1px solid #E5E7EB; "
            "border-radius: 5px; background-color: #FFFFFF; color: #4B5563; } "
            "QPushButton:checked { background-color: #FCE4EE; color: #831843; border-color: #F4B6CE; } "
            "QPushButton:hover:!checked { background-color: #FFF4F8; color: #831843; border-color: #F3D1DF; }"
        )
        self.src_btn_group = QButtonGroup(self)
        self.src_btn_group.setExclusive(True)

        self.btn_src_folder = QPushButton("📁 Thư mục DU_LIEU chuẩn")
        self.btn_src_folder.setCheckable(True)
        self.btn_src_folder.setStyleSheet(src_btn_style)
        self.btn_src_folder.setToolTip(
            "Đọc trực tiếp từ các thư mục con trong DU_LIEU (mỗi thư mục con gồm 1 thong_tin.txt + 1 file .xlsx)."
        )
        self.btn_src_folder.clicked.connect(lambda _chk: self._set_data_entry_source("FOLDER"))

        self.btn_src_excel = QPushButton("📊 Excel TK/MK + Thư mục file kê khai")
        self.btn_src_excel.setCheckable(True)
        self.btn_src_excel.setStyleSheet(src_btn_style)
        self.btn_src_excel.setToolTip(
            "Chọn File Excel TK/MK (đã có mật khẩu) + Thư mục chứa file kê khai lộn xộn → tool tự ghép vào DU_LIEU "
            "và nạp thẳng hàng đợi Nhập liệu (KHÔNG chạy bước Lấy/Đổi mật khẩu)."
        )
        self.btn_src_excel.clicked.connect(lambda _chk: self._set_data_entry_source("EXCEL"))

        self.src_btn_group.addButton(self.btn_src_folder)
        self.src_btn_group.addButton(self.btn_src_excel)
        src_lay.addWidget(self.btn_src_folder)
        src_lay.addWidget(self.btn_src_excel)

        self.lbl_src_hint = QLabel("")
        self.lbl_src_hint.setStyleSheet("color: #6B7280; font-size: 8.5pt;")
        src_lay.addWidget(self.lbl_src_hint)
        src_lay.addStretch()
        root_layout.addWidget(self.m2_source_bar)

        # ==== ROW 1: Card A — Account Excel & Unordered Excel Source Folder (Modes 1 & 3) ====
        self.acc_box = QGroupBox("Nguồn Excel tài khoản && Thư mục file kê khai (100% Excel cục bộ)")
        acc_form = QFormLayout(self.acc_box)
        acc_form.setContentsMargins(10, 8, 10, 8)
        acc_form.setSpacing(6)

        self.ed_acc_excel = QLineEdit()
        self.ed_acc_excel.setPlaceholderText("Chọn file Excel danh sách tài khoản (.xlsx — hỗ trợ mẫu gọn mới & mẫu A:AA cũ)...")
        self.btn_pick_acc = QPushButton("Chọn file...")
        self.btn_pick_acc.clicked.connect(self._pick_account_excel)
        self.btn_create_tpl = QPushButton("+ Tạo Excel mẫu")
        self.btn_create_tpl.setStyleSheet(
            "QPushButton { background-color: #FCEBF2; color: #831843; font-weight: bold; border: 1px solid #F3C2D6; padding: 5px 10px; } "
            "QPushButton:hover { background-color: #FADCE8; border-color: #EEA9C6; }"
        )
        self.btn_create_tpl.clicked.connect(self._on_create_template_xlsx)
        btn_open_acc = QPushButton("Mở Excel")
        btn_open_acc.clicked.connect(self._on_open_account_excel)
        acc_form.addRow(
            "File Excel tài khoản:",
            self._hbox(self.ed_acc_excel, self.btn_pick_acc, self.btn_create_tpl, btn_open_acc),
        )

        self.ed_excel_src_dir = QLineEdit()
        self.ed_excel_src_dir.setPlaceholderText("Chọn thư mục chứa các file Excel kê khai lộn xộn (tên file có mã CP-..., QH-..., Đ-...)...")
        self.btn_pick_excel_src = QPushButton("Chọn thư mục...")
        self.btn_pick_excel_src.clicked.connect(
            lambda: self._pick_dir(self.ed_excel_src_dir, "Chọn thư mục chứa các file Excel kê khai lộn xộn")
        )
        self.btn_match_now = QPushButton("Ghép && Đối soát → DU_LIEU")
        self.btn_match_now.setStyleSheet(
            "QPushButton { background-color: #FCEBF2; color: #831843; font-weight: bold; border: 1px solid #F3C2D6; padding: 5px 10px; } "
            "QPushButton:hover { background-color: #FADCE8; border-color: #EEA9C6; }"
        )
        self.btn_match_now.clicked.connect(self._on_reconcile_and_materialize)
        self.row_excel_src_widget = self._hbox(self.ed_excel_src_dir, self.btn_pick_excel_src, self.btn_match_now)
        self.lbl_excel_src = QLabel("Thư mục Excel kê khai:")
        acc_form.addRow(self.lbl_excel_src, self.row_excel_src_widget)

        self.lbl_upper_sec = QLabel("TK Bí thư Cấp trên (3 cấp):")
        self.lbl_upper_sec.setStyleSheet("font-weight: bold; color: #831843;")
        self.ed_upper_secretary = QLineEdit()
        self.ed_upper_secretary.setPlaceholderText(
            "VD: pheduyet_tinh | MatKhauTinh123 — dùng khi ghép file 3 cấp từ Excel (nguồn DU_LIEU chuẩn đọc trực tiếp dòng 1 thong_tin.txt)"
        )
        self.ed_upper_secretary.setStyleSheet(
            "QLineEdit { border: 1.5px solid #F4B6CE; background-color: #FFFFFF; } "
            "QLineEdit:focus { border: 1.5px solid #EC8FB5; background-color: #FFFFFF; }"
        )
        acc_form.addRow(self.lbl_upper_sec, self.ed_upper_secretary)

        self.lbl_admin_cred = QLabel("TK Quản trị (tự đăng nhập):")
        self.ed_admin_user = QLineEdit()
        self.ed_admin_user.setPlaceholderText("Tên đăng nhập quản trị (để trống = đăng nhập tay)")
        self.ed_admin_user.setMaximumWidth(250)
        self.ed_admin_pass = QLineEdit()
        self.ed_admin_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_admin_pass.setPlaceholderText("Mật khẩu quản trị (tự động ẩn trong log)")
        self.ed_admin_pass.setMaximumWidth(250)
        self.btn_toggle_admin_pass = QPushButton("👁")
        self.btn_toggle_admin_pass.setCheckable(True)
        self.btn_toggle_admin_pass.setFixedWidth(34)
        self.btn_toggle_admin_pass.setToolTip("Hiện / Ẩn mật khẩu quản trị")
        self.btn_toggle_admin_pass.toggled.connect(
            lambda checked: self.ed_admin_pass.setEchoMode(
                QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
            )
        )
        self.lbl_admin_hint = QLabel("(Tự điền đăng nhập Chrome Quản trị khi vào /nguoi-dung)")
        self.lbl_admin_hint.setStyleSheet("color: #6B7280; font-size: 8.5pt;")
        self.row_admin_cred_widget = self._hbox(
            self.ed_admin_user,
            self.ed_admin_pass,
            self.btn_toggle_admin_pass,
            self.lbl_admin_hint,
        )
        acc_form.addRow(self.lbl_admin_cred, self.row_admin_cred_widget)

        acc_opts = QHBoxLayout()
        self.lbl_filter_ward_inline = QLabel("Lọc Xã/phường:")
        acc_opts.addWidget(self.lbl_filter_ward_inline)
        self.ed_filter_ward = QLineEdit()
        self.ed_filter_ward.setPlaceholderText("Để trống = chạy tất cả")
        self.ed_filter_ward.setMaximumWidth(220)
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
        self.lbl_acc_opts = QLabel("Tùy chọn Lấy/Đổi MK:")
        acc_form.addRow(self.lbl_acc_opts, acc_opts)

        root_layout.addWidget(self.acc_box)

        # ==== ROW 2: Card B — Compact Workspace Config + Collapsible Advanced Settings (Modes 2 & 3) ====
        self.cfg_box = QGroupBox("Thư mục dữ liệu && Kỳ kê khai")
        cfg_outer = QVBoxLayout(self.cfg_box)
        cfg_outer.setContentsMargins(10, 6, 10, 8)
        cfg_outer.setSpacing(6)

        # Row 1 of Card B: DU_LIEU folder picker (ONLY shown in Mode 2 'Thư mục DU_LIEU chuẩn'!)
        self.data_dir_row_widget = QWidget()
        data_row = QHBoxLayout(self.data_dir_row_widget)
        data_row.setContentsMargins(0, 0, 0, 0)
        data_row.setSpacing(6)
        data_row.addWidget(QLabel("Thư mục DU_LIEU:"))
        self.ed_data_dir = QLineEdit()
        self.ed_data_dir.setPlaceholderText("Chọn thư mục chứa các thư mục con đơn vị...")
        self.btn_pick_data = QPushButton("Chọn...")
        self.btn_pick_data.clicked.connect(lambda: self._pick_dir(self.ed_data_dir, "Chọn thư mục DU_LIEU"))
        btn_open_data = QPushButton("Mở")
        btn_open_data.setToolTip("Mở thư mục DU_LIEU trong Windows Explorer")
        btn_open_data.clicked.connect(self._on_open_data_dir)
        data_row.addWidget(self.ed_data_dir, 1)
        data_row.addWidget(self.btn_pick_data)
        data_row.addWidget(btn_open_data)
        cfg_outer.addWidget(self.data_dir_row_widget)

        # Row 2 of Card B (always visible — single slim row in Excel/Mode 3!): Period + quick checkboxes + Advanced toggle
        sub_row = QHBoxLayout()
        sub_row.setSpacing(10)
        sub_row.addWidget(QLabel("Kỳ kê khai:"))
        self.ed_period = QLineEdit()
        self.ed_period.setPlaceholderText("VD: Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026")
        self.ed_period.setMinimumWidth(290)
        self.ed_period.setMaximumWidth(360)
        sub_row.addWidget(self.ed_period)

        self.chk_pipeline_parallel = QCheckBox("⚡ Tối ưu tốc độ")
        self.chk_pipeline_parallel.setStyleSheet("QCheckBox { font-weight: bold; color: #831843; }")
        self.chk_pipeline_parallel.setToolTip(
            "Chạy dây chuyền 3 làn song song: Chrome A trả trước tối đa 1 đơn vị (N+1) + "
            "App Desktop nhập liệu liên tục + Chrome B duyệt & đóng gói ngay khi nộp xong.\n"
            "Khi bật, 2 trình duyệt Web tự chạy ẩn (1920×1080) để App Desktop giữ toàn màn hình "
            "không bị tranh focus, và tự khóa chống trùng nếu 2 đơn vị chung 1 TK Bí thư."
        )
        self.chk_continue_on_error = QCheckBox("Đơn vị lỗi → chuyển ĐV khác")
        self.chk_continue_on_error.setToolTip("Khi 1 đơn vị gặp lỗi sau đủ số lần thử lại, ghi báo cáo lỗi và tự động chuyển sang đơn vị kế tiếp.")
        self.chk_chrome = QCheckBox("Dùng Chrome cài sẵn")
        self.chk_headless = QCheckBox("Chạy ẩn Web")
        sub_row.addWidget(self.chk_pipeline_parallel)
        sub_row.addWidget(self.chk_continue_on_error)
        sub_row.addWidget(self.chk_chrome)
        sub_row.addWidget(self.chk_headless)
        sub_row.addStretch()

        self.btn_toggle_advanced = QPushButton("⚙ Cài đặt nâng cao ▸")
        self.btn_toggle_advanced.setToolTip("Mở/đóng cấu hình nâng cao: Thư mục ghép tạm DU_LIEU, BAO_CAO, File App .exe, URL Web, Timeout, CDP")
        self.btn_toggle_advanced.setCheckable(True)
        self.btn_toggle_advanced.setChecked(False)
        self.btn_toggle_advanced.setStyleSheet(
            "QPushButton { background-color: #FFF6FA; color: #5C223B; border: 1px solid #F3D1DF; "
            "border-radius: 5px; padding: 4px 10px; font-size: 8.5pt; } "
            "QPushButton:checked { background-color: #FCE4EE; color: #831843; border-color: #F0A3C2; }"
        )
        self.btn_toggle_advanced.toggled.connect(self._on_toggle_advanced_settings)
        sub_row.addWidget(self.btn_toggle_advanced)
        cfg_outer.addLayout(sub_row)

        # Collapsible Advanced Settings panel (hidden by default so table gets maximum space!)
        self.advanced_panel = QFrame()
        self.advanced_panel.setObjectName("advancedPanel")
        self.advanced_panel.setStyleSheet(
            "QFrame#advancedPanel { background-color: #FFFFFF; border: 1px solid #EAECEF; border-radius: 6px; }"
        )
        adv_grid = QHBoxLayout(self.advanced_panel)
        adv_grid.setContentsMargins(10, 8, 10, 8)
        adv_grid.setSpacing(14)

        left_adv = QFormLayout()
        left_adv.setSpacing(6)

        # Dedicated staging folder for Excel / Mode 3 materialization (isolated from custom DU_LIEU!)
        self.lbl_adv_data_dir = QLabel("Thư mục ghép tạm (DU_LIEU_GHEP):")
        self.ed_data_dir_adv = QLineEdit()
        self.ed_data_dir_adv.setToolTip(
            "Thư mục ghép tạm riêng cho nguồn Excel TK/MK & Chế độ 3 Toàn trình "
            "(tách biệt hoàn toàn với Thư mục DU_LIEU gốc để không bao giờ ghi trộn dữ liệu)."
        )
        self.btn_pick_data_adv = QPushButton("Chọn...")
        self.btn_pick_data_adv.clicked.connect(lambda: self._pick_dir(self.ed_data_dir_adv, "Chọn thư mục ghép tạm DU_LIEU_GHEP"))
        btn_open_data_adv = QPushButton("Mở")
        btn_open_data_adv.clicked.connect(self._on_open_staging_dir)
        self.adv_data_dir_row = self._hbox(self.ed_data_dir_adv, self.btn_pick_data_adv, btn_open_data_adv)
        left_adv.addRow(self.lbl_adv_data_dir, self.adv_data_dir_row)

        self.ed_report_dir = QLineEdit()
        btn_rep = QPushButton("Chọn...")
        btn_rep.clicked.connect(lambda: self._pick_dir(self.ed_report_dir, "Chọn thư mục BAO_CAO"))
        left_adv.addRow("Thư mục BAO_CAO:", self._hbox(self.ed_report_dir, btn_rep))

        self.ed_desktop_exe = QLineEdit()
        btn_exe = QPushButton("Chọn...")
        btn_exe.clicked.connect(self._pick_exe)
        left_adv.addRow("File Kê khai VTVL (.exe):", self._hbox(self.ed_desktop_exe, btn_exe))

        self.ed_web_url = QLineEdit()
        left_adv.addRow("URL Cổng Web:", self.ed_web_url)

        right_adv = QFormLayout()
        right_adv.setSpacing(6)
        self.ed_reason = QLineEdit()
        right_adv.addRow("Lý do trả lại / Giải trình:", self.ed_reason)

        nums_row = QHBoxLayout()
        nums_row.setSpacing(6)
        self.sp_retries = QSpinBox()
        self.sp_retries.setRange(1, 10)
        self.sp_retries.setMinimumWidth(56)
        self.sp_timeout = QSpinBox()
        self.sp_timeout.setRange(10, 300)
        self.sp_timeout.setMinimumWidth(64)
        self.sp_stability = QSpinBox()
        self.sp_stability.setRange(2, 60)
        self.sp_stability.setMinimumWidth(56)
        self.sp_cdp = QSpinBox()
        self.sp_cdp.setRange(1024, 65535)
        self.sp_cdp.setMinimumWidth(78)
        nums_row.addWidget(QLabel("Thử lại:"))
        nums_row.addWidget(self.sp_retries)
        nums_row.addWidget(QLabel("Timeout(s):"))
        nums_row.addWidget(self.sp_timeout)
        nums_row.addWidget(QLabel("Chờ thư mục(s):"))
        nums_row.addWidget(self.sp_stability)
        nums_row.addWidget(QLabel("CDP:"))
        nums_row.addWidget(self.sp_cdp)
        nums_row.addStretch()
        right_adv.addRow("Tham số ổn định:", nums_row)

        adv_grid.addLayout(left_adv, 1)
        adv_grid.addLayout(right_adv, 1)
        self.advanced_panel.setVisible(False)
        cfg_outer.addWidget(self.advanced_panel)

        root_layout.addWidget(self.cfg_box)

        # ==== ROW 3: Mode-Specific Action Bars + Shared Emergency Stop ====
        action_outer = QHBoxLayout()
        action_outer.setSpacing(6)

        primary_green = (
            "QPushButton { background-color: #FAD4E4; color: #7A1641; font-weight: bold; border: 1.5px solid #EE9FC0; padding: 0 15px; border-radius: 6px; } "
            "QPushButton:hover { background-color: #F7C0D7; } "
            "QPushButton:disabled { background-color: #F9FAFB; color: #9CA3AF; border-color: #E5E7EB; }"
        )
        primary_blue = (
            "QPushButton { background-color: #FCEBF2; color: #831843; font-weight: bold; border: 1px solid #F3C2D6; padding: 0 12px; border-radius: 6px; } "
            "QPushButton:hover { background-color: #FADCE8; } "
            "QPushButton:disabled { background-color: #F9FAFB; color: #9CA3AF; border-color: #E5E7EB; }"
        )
        warn_amber = (
            "QPushButton { background-color: #FCEBF2; color: #831843; font-weight: bold; border: 1px solid #F3C2D6; padding: 0 12px; border-radius: 6px; } "
            "QPushButton:hover { background-color: #FADCE8; } "
            "QPushButton:disabled { background-color: #F9FAFB; color: #9CA3AF; border-color: #E5E7EB; }"
        )
        step1_style = (
            "QPushButton { background-color: #FCEBF2; color: #831843; font-weight: bold; border: 1.5px solid #F0A3C2; padding: 0 13px; border-radius: 6px; } "
            "QPushButton:hover { background-color: #FAD8E7; } "
            "QPushButton:disabled { background-color: #F9FAFB; color: #9CA3AF; border-color: #E5E7EB; }"
        )

        # --- Mode 1 Action Buttons ---
        self.bar_mode1 = QWidget()
        m1_lay = QHBoxLayout(self.bar_mode1)
        m1_lay.setContentsMargins(0, 0, 0, 0)
        m1_lay.setSpacing(6)

        self.btn_m1_reload = QPushButton("① Xem trước Excel TK")
        self.btn_m1_reload.setMinimumHeight(36)
        self.btn_m1_reload.setStyleSheet(step1_style)
        self.btn_m1_reload.clicked.connect(self._on_preview_account_excel)

        self.btn_m1_run = QPushButton("▶ ② Bắt đầu Lấy && Đổi TK/MK")
        self.btn_m1_run.setMinimumHeight(36)
        self.btn_m1_run.setStyleSheet(primary_green)
        self.btn_m1_run.clicked.connect(self._on_run_mode1_account_setup)

        self.btn_m1_resolve = QPushButton("Tự dò TK (F/K)")
        self.btn_m1_resolve.setMinimumHeight(36)
        self.btn_m1_resolve.setStyleSheet(primary_blue)
        self.btn_m1_resolve.clicked.connect(self._on_run_resolve_accounts)

        self.btn_m1_org = QPushButton("Lấy Mã cơ quan (/to-chuc)")
        self.btn_m1_org.setMinimumHeight(36)
        self.btn_m1_org.setStyleSheet(warn_amber)
        self.btn_m1_org.clicked.connect(self._on_run_fetch_org_codes)

        for b in (self.btn_m1_reload, self.btn_m1_run, self.btn_m1_resolve, self.btn_m1_org):
            m1_lay.addWidget(b)
        action_outer.addWidget(self.bar_mode1)

        # --- Mode 2 Action Buttons (Cleanly grouped primary + utility buttons) ---
        self.bar_mode2 = QWidget()
        m2_lay = QHBoxLayout(self.bar_mode2)
        m2_lay.setContentsMargins(0, 0, 0, 0)
        m2_lay.setSpacing(6)

        self.btn_preview = QPushButton("① Kiểm tra hàng đợi")
        self.btn_preview.setToolTip("Quét & kiểm tra toàn bộ thư mục con trong DU_LIEU trước khi chạy")
        self.btn_preview.setMinimumHeight(36)
        self.btn_preview.setStyleSheet(step1_style)
        self.btn_preview.clicked.connect(self._on_preview_queue)

        self.btn_start = QPushButton("▶ ② Bắt đầu / Tiếp tục")
        self.btn_start.setToolTip("Chạy tuần tự tất cả đơn vị hợp lệ trong hàng đợi")
        self.btn_start.setMinimumHeight(36)
        self.btn_start.setEnabled(False)
        self.btn_start.setStyleSheet(primary_green)
        self.btn_start.clicked.connect(self._on_start_run)

        self.btn_run_selected = QPushButton("▷ Chạy dòng chọn")
        self.btn_run_selected.setToolTip("Chạy riêng các dòng đang chọn trên bảng (cho phép chọn bước bắt đầu)")
        self.btn_run_selected.setMinimumHeight(36)
        self.btn_run_selected.setEnabled(False)
        self.btn_run_selected.setStyleSheet(primary_blue)
        self.btn_run_selected.clicked.connect(self._on_run_selected)

        self.btn_remove_selected = QPushButton("✕ Bỏ dòng chọn")
        self.btn_remove_selected.setToolTip("Bỏ đơn vị đang chọn khỏi hàng đợi (không xóa file gốc trong DU_LIEU)")
        self.btn_remove_selected.setMinimumHeight(36)
        self.btn_remove_selected.setEnabled(False)
        self.btn_remove_selected.setStyleSheet(warn_amber)
        self.btn_remove_selected.clicked.connect(self._on_remove_selected)

        sep_m2 = QFrame()
        sep_m2.setFrameShape(QFrame.Shape.VLine)
        sep_m2.setStyleSheet("color: #E5E7EB;")

        self.btn_rescan = QPushButton("↻ Quét mới")
        self.btn_rescan.setToolTip("Quét bổ sung thư mục đơn vị mới vừa chép vào DU_LIEU")
        self.btn_rescan.setMinimumHeight(36)
        self.btn_rescan.clicked.connect(self._on_manual_rescan)

        self.btn_health = QPushButton("⚡ Kiểm tra Web/App")
        self.btn_health.setToolTip("Kiểm tra kết nối cổng Web và Desktop App Kê khai VTVL")
        self.btn_health.setMinimumHeight(36)
        self.btn_health.clicked.connect(self._on_health_check)

        self.btn_open_report = QPushButton("📂 BAO_CAO")
        self.btn_open_report.setToolTip("Mở thư mục chứa file báo cáo ket_qua.xlsx, nhật ký và ảnh lỗi")
        self.btn_open_report.setMinimumHeight(36)
        self.btn_open_report.clicked.connect(self._on_open_report_dir)

        for w in (
            self.btn_preview,
            self.btn_start,
            self.btn_run_selected,
            self.btn_remove_selected,
            sep_m2,
            self.btn_rescan,
            self.btn_health,
            self.btn_open_report,
        ):
            m2_lay.addWidget(w)
        action_outer.addWidget(self.bar_mode2)

        # --- Mode 3 Action Buttons (Toàn trình) ---
        self.bar_mode3 = QWidget()
        m3_lay = QHBoxLayout(self.bar_mode3)
        m3_lay.setContentsMargins(0, 0, 0, 0)
        m3_lay.setSpacing(6)

        self.btn_m3_preview = QPushButton("① Kiểm tra && Đối soát")
        self.btn_m3_preview.setToolTip("Đối soát file Excel tài khoản với thư mục Excel kê khai & ghép vào DU_LIEU")
        self.btn_m3_preview.setMinimumHeight(36)
        self.btn_m3_preview.setStyleSheet(step1_style)
        self.btn_m3_preview.clicked.connect(self._on_reconcile_and_materialize)

        self.btn_m3_run_full = QPushButton("▶ ② Chạy Toàn trình (Đổi MK → Ghép → Nhập liệu)")
        self.btn_m3_run_full.setMinimumHeight(36)
        self.btn_m3_run_full.setStyleSheet(primary_green)
        self.btn_m3_run_full.clicked.connect(self._on_run_mode3_full_pipeline)

        self.btn_m3_run_sel = QPushButton("▷ Chạy dòng chọn")
        self.btn_m3_run_sel.setMinimumHeight(36)
        self.btn_m3_run_sel.setEnabled(False)
        self.btn_m3_run_sel.setStyleSheet(primary_blue)
        self.btn_m3_run_sel.clicked.connect(self._on_run_selected)

        self.btn_m3_remove = QPushButton("✕ Bỏ dòng chọn")
        self.btn_m3_remove.setMinimumHeight(36)
        self.btn_m3_remove.setEnabled(False)
        self.btn_m3_remove.setStyleSheet(warn_amber)
        self.btn_m3_remove.clicked.connect(self._on_remove_selected)

        self.btn_m3_report = QPushButton("📂 BAO_CAO")
        self.btn_m3_report.setMinimumHeight(36)
        self.btn_m3_report.clicked.connect(self._on_open_report_dir)

        for b in (self.btn_m3_preview, self.btn_m3_run_full, self.btn_m3_run_sel, self.btn_m3_remove, self.btn_m3_report):
            m3_lay.addWidget(b)
        action_outer.addWidget(self.bar_mode3)

        action_outer.addStretch()

        self.btn_stop = QPushButton("■ DỪNG KHẨN CẤP (Ctrl+Shift+Q)")
        self.btn_stop.setMinimumHeight(36)
        self.btn_stop.setEnabled(False)
        self.btn_stop.setStyleSheet(
            "QPushButton { background-color: #FDE2E7; color: #9F1239; font-weight: bold; border: 1.5px solid #F39CAB; padding: 0 14px; border-radius: 6px; } "
            "QPushButton:hover { background-color: #FBCAD3; } "
            "QPushButton:disabled { background-color: #F9FAFB; color: #B8A5AC; border-color: #E5E7EB; }"
        )
        self.btn_stop.clicked.connect(self._on_emergency_stop)
        action_outer.addWidget(self.btn_stop)

        root_layout.addLayout(action_outer)

        # ==== ROW 4 & 5: Splitter — Clean White Table Card (Top) + Clean White Live Log Card (Bottom) ====
        splitter = QSplitter(Qt.Orientation.Vertical)

        # --- Table Card (KPI + Instant Search/Filter + Table) ---
        table_card = QFrame()
        table_card.setObjectName("tableCard")
        tc_lay = QVBoxLayout(table_card)
        tc_lay.setContentsMargins(0, 0, 0, 0)
        tc_lay.setSpacing(0)

        kpi_bar = QFrame()
        kpi_bar.setStyleSheet("QFrame { background-color: #FFFFFF; border-bottom: 1px solid #EAECEF; border-top-left-radius: 7px; border-top-right-radius: 7px; }")
        kpi_row = QHBoxLayout(kpi_bar)
        kpi_row.setContentsMargins(10, 6, 10, 6)
        kpi_row.setSpacing(8)

        self.lbl_stats = QLabel("Sẵn sàng. Chọn chế độ ở thanh trên để bắt đầu.")
        self.lbl_stats.setStyleSheet("font-weight: bold; color: #1F2937;")
        kpi_row.addWidget(self.lbl_stats, 1)

        self.ed_table_search = QLineEdit()
        self.ed_table_search.setPlaceholderText("🔍 Tìm nhanh tên đơn vị, mã, xã...")
        self.ed_table_search.setClearButtonEnabled(True)
        self.ed_table_search.setFixedWidth(220)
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
        self.progress.setFixedWidth(175)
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

        # --- Soft Pastel Live Log Card (harmonized with light pastel theme!) ---
        log_card = QFrame()
        log_card.setObjectName("logCard")
        lc_lay = QVBoxLayout(log_card)
        lc_lay.setContentsMargins(0, 0, 0, 0)
        lc_lay.setSpacing(0)

        log_hdr = QFrame()
        log_hdr.setStyleSheet(
            "QFrame { background-color: #F8F9FA; border-bottom: 1px solid #EAECEF; "
            "border-top-left-radius: 7px; border-top-right-radius: 7px; }"
        )
        lh_lay = QHBoxLayout(log_hdr)
        lh_lay.setContentsMargins(10, 5, 8, 5)
        lbl_log_t = QLabel("Nhật ký hoạt động trực tiếp (mật khẩu tự động ẩn)")
        lbl_log_t.setStyleSheet("color: #1F2937; font-weight: bold; font-size: 8.5pt;")
        lh_lay.addWidget(lbl_log_t)
        lh_lay.addStretch()

        log_btn_css = (
            "QPushButton { background-color: #FFF6FA; color: #5C223B; border: 1px solid #F3D1DF; "
            "border-radius: 5px; padding: 2px 9px; font-size: 8pt; } "
            "QPushButton:hover { background-color: #FCE8F1; border-color: #EEA9C6; color: #831843; }"
        )
        btn_clear_log = QPushButton("Xóa nhật ký")
        btn_clear_log.setStyleSheet(log_btn_css)
        btn_clear_log.clicked.connect(lambda: self.log_box.clear())
        btn_open_log = QPushButton("Mở file log")
        btn_open_log.setStyleSheet(log_btn_css)
        btn_open_log.clicked.connect(self._on_open_log_file)
        lh_lay.addWidget(btn_clear_log)
        lh_lay.addWidget(btn_open_log)
        lc_lay.addWidget(log_hdr)

        self.log_box = QPlainTextEdit()
        self.log_box.setObjectName("liveLogBox")
        self.log_box.setReadOnly(True)
        self.log_box.setMaximumBlockCount(4000)
        self.log_box.setFont(QFont("Consolas", 9))
        lc_lay.addWidget(self.log_box, 1)

        splitter.addWidget(table_card)
        splitter.addWidget(log_card)
        splitter.setSizes([470, 185])
        root_layout.addWidget(splitter, 1)

    def _on_toggle_advanced_settings(self, expanded: bool) -> None:
        self.advanced_panel.setVisible(expanded)
        arrow = "▾" if expanded else "▸"
        self.btn_toggle_advanced.setText(f"⚙ Cài đặt nâng cao {arrow}")

    def _on_open_data_dir(self) -> None:
        path = Path(self.ed_data_dir.text().strip() or str(get_app_base_dir() / "DU_LIEU"))
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(str(path))

    def _on_open_staging_dir(self) -> None:
        path = Path(self.ed_data_dir_adv.text().strip() or str(get_app_base_dir() / "DU_LIEU_GHEP"))
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(str(path))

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

    def _on_open_log_file(self) -> None:
        rep_dir = Path(self.ed_report_dir.text().strip() or str(get_app_base_dir() / "BAO_CAO"))
        log_file = rep_dir / "nhat_ky_chay.log"
        if log_file.exists():
            os.startfile(str(log_file))
        else:
            QMessageBox.information(self, "Chưa có file nhật ký", f"Chưa có file nhật ký tại:\n{log_file}")

    def _apply_table_filter(self) -> None:
        query = (self.ed_table_search.text() or "").strip().lower()
        status_idx = self.cmb_status_filter.currentIndex()
        is_acc = self._current_mode == AppMode.ACCOUNT_SETUP

        for r in range(self.table.rowCount()):
            row_texts = []
            for c in range(self.table.columnCount()):
                it = self.table.item(r, c)
                if it is not None:
                    row_texts.append(it.text().lower())
            joined = " ".join(row_texts)

            ok_query = (not query) or (query in joined)
            ok_status = True
            if status_idx > 0:
                if is_acc:
                    st_txt = " ".join(
                        (self.table.item(r, col).text().lower() if self.table.item(r, col) else "")
                        for col in (7, 10, 11)
                    )
                    if status_idx == 1:  # Chờ xử lý
                        ok_status = "chờ" in st_txt and "success" not in st_txt
                    elif status_idx == 2:  # Đang chạy
                        ok_status = "running" in st_txt or "đang" in st_txt
                    elif status_idx == 3:  # Hoàn thành
                        ok_status = "success" in st_txt or "skipped_no_force" in st_txt
                    elif status_idx == 4:  # Lỗi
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
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            return
        idx = self.table.indexAt(pos)
        if not idx.isValid():
            return
        if not self.table.selectionModel().isRowSelected(idx.row()):
            self.table.selectRow(idx.row())

        menu = QMenu(self)
        act_run = QAction("▷ Chạy đơn vị đang chọn...", self)
        act_run.setEnabled((not self._is_busy) and len(self._validated_units) > 0)
        act_run.triggered.connect(self._on_run_selected)

        act_open = QAction("📂 Mở thư mục đơn vị", self)
        act_open.triggered.connect(lambda: self._open_row_unit_folder(idx.row()))

        act_del = QAction("✕ Xóa khỏi hàng đợi", self)
        act_del.setEnabled(not self._is_busy)
        act_del.triggered.connect(self._on_remove_selected)

        menu.addAction(act_run)
        menu.addAction(act_open)
        menu.addSeparator()
        menu.addAction(act_del)
        menu.exec(self.table.viewport().mapToGlobal(pos))

    def _on_table_double_clicked(self, row: int, _col: int) -> None:
        if self._current_mode == AppMode.ACCOUNT_SETUP:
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

    def _update_guide_banner(self) -> None:
        is_3 = self._hierarchy_levels == 3
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            tier_note = (
                "Loại 3 cấp chỉ thêm 1 TK Bí thư Tỉnh cố định khi ghép file ở Chế độ 3 — Chế độ 1 vẫn đổi MK Bí thư Xã & ĐV bình thường."
                if is_3
                else "Chọn File Excel tài khoản (.xlsx) → Bấm ① Xem trước → ② Bắt đầu Lấy & Đổi TK/MK (tự mở Chrome Quản trị nếu cần)."
            )
            self.lbl_guide.setText(f"<b>Chế độ 1 (Lấy & đổi TK/MK):</b> {tier_note}")
        elif self._current_mode == AppMode.DATA_ENTRY:
            use_excel = self._data_entry_source == "EXCEL"
            if use_excel:
                if is_3:
                    self.lbl_guide.setText(
                        "<b>Chế độ 2 (Nhập liệu · Từ Excel TK/MK) · 3 cấp:</b> Chọn File Excel TK/MK + Thư mục file kê khai + "
                        "điền 1 dòng <b>TK Bí thư Cấp trên (TK | MK)</b> → Bấm <b>① Ghép &amp; Kiểm tra</b> (không đổi MK) → <b>▶ ② Bắt đầu / Tiếp tục</b>."
                    )
                else:
                    self.lbl_guide.setText(
                        "<b>Chế độ 2 (Nhập liệu · Từ Excel TK/MK) · 2 cấp:</b> Chọn File Excel TK/MK + Thư mục file kê khai lộn xộn → "
                        "Bấm <b>① Ghép &amp; Kiểm tra</b> (tự ghép vào thư mục tạm, không đổi MK) → <b>▶ ② Bắt đầu / Tiếp tục</b>."
                    )
            elif is_3:
                self.lbl_guide.setText(
                    "<b>Chế độ 2 (Nhập liệu) · 3 cấp (2 Bí thư):</b> File <code>thong_tin.txt</code> gồm <b>4 dòng</b> "
                    "(BT Cấp trên | MK → BT Cấp dưới | MK → ĐV | MK → Mã ĐV). "
                    "Bấm <b>① Kiểm tra hàng đợi</b> → <b>② Bắt đầu / Tiếp tục</b> (chuột phải vào dòng để chạy lẻ hoặc chọn bước)."
                )
            else:
                self.lbl_guide.setText(
                    "<b>Chế độ 2 (Nhập liệu) · 2 cấp (1 Bí thư):</b> File <code>thong_tin.txt</code> gồm <b>3 dòng</b> "
                    "(BT | MK → ĐV | MK → Mã ĐV). "
                    "Bấm <b>① Kiểm tra hàng đợi</b> → <b>② Bắt đầu / Tiếp tục</b> (chuột phải vào dòng để chạy lẻ hoặc chọn bước)."
                )
        else:
            if is_3:
                self.lbl_guide.setText(
                    "<b>Chế độ 3 (Toàn trình) · 3 cấp (2 Bí thư):</b> Chọn File Excel TK + Thư mục Excel kê khai + "
                    "điền 1 dòng <b>TK Bí thư Cấp trên (TK | MK)</b> → Bấm <b>② Chạy Toàn trình</b> (tự đổi MK → ghép 4 dòng → nhập liệu)."
                )
            else:
                self.lbl_guide.setText(
                    "<b>Chế độ 3 (Toàn trình) · 2 cấp (1 Bí thư):</b> Chọn File Excel TK + Thư mục chứa file Excel kê khai lộn xộn → "
                    "Bấm <b>① Kiểm tra & Đối soát</b> hoặc <b>② Chạy Toàn trình</b>."
                )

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
        widths = [40, 108, 142, 175, 155, 106, 155, 92, 92, 138]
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
        widths = [40, 46, 120, 175, 138, 148, 92, 104, 130, 92, 104]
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
    def _sync_input_visibility(self) -> None:
        is_m1 = self._current_mode == AppMode.ACCOUNT_SETUP
        is_m2 = self._current_mode == AppMode.DATA_ENTRY
        is_m3 = self._current_mode == AppMode.FULL_PIPELINE
        m2_excel = is_m2 and (self._data_entry_source == "EXCEL")

        self.m2_source_bar.setVisible(is_m2)
        self.acc_box.setVisible(is_m1 or is_m3 or m2_excel)
        self.cfg_box.setVisible(is_m2 or is_m3)
        self.bar_mode1.setVisible(is_m1)
        self.bar_mode2.setVisible(is_m2)
        self.bar_mode3.setVisible(is_m3)

        # Hide DU_LIEU folder from main Card B whenever running from Excel + declaration folder
        # (it remains cleanly tucked inside Advanced Settings as an optional staging folder)
        uses_excel_source = is_m3 or m2_excel
        self.data_dir_row_widget.setVisible(not uses_excel_source)
        self.lbl_adv_data_dir.setVisible(uses_excel_source)
        self.adv_data_dir_row.setVisible(uses_excel_source)
        self.cfg_box.setTitle(
            "Kỳ kê khai && Tùy chọn chạy" if uses_excel_source else "Thư mục dữ liệu && Kỳ kê khai"
        )

        # Hide Mode-1-only password-change checkboxes & Admin login box when in Mode 2 (Excel source)
        show_pwd_opts = is_m1 or is_m3
        self.lbl_admin_cred.setVisible(show_pwd_opts)
        self.row_admin_cred_widget.setVisible(show_pwd_opts)
        self.chk_acc_retry.setVisible(show_pwd_opts)
        self.chk_acc_dryrun.setVisible(show_pwd_opts)
        self.chk_must_change_reset.setVisible(show_pwd_opts)
        self.lbl_filter_ward_inline.setVisible(show_pwd_opts)
        self.lbl_acc_opts.setText("Tùy chọn Lấy/Đổi MK:" if show_pwd_opts else "Lọc Xã/phường:")

        # In Mode 3 and Mode 2 (Excel source), the primary Step 1 button already reconciles & materializes
        self.btn_match_now.setVisible(is_m1)
        show_upper_input = (self._hierarchy_levels == 3) and (is_m1 or is_m3 or m2_excel)
        self.lbl_upper_sec.setVisible(show_upper_input)
        self.ed_upper_secretary.setVisible(show_upper_input)

        if m2_excel:
            self.btn_create_tpl.setToolTip(
                "Tạo file Excel mẫu cho Chế độ 2 (Nhập liệu): tô màu xanh dương B–D và xanh bạc hà F–I (TK & MK đang dùng), để trắng cột J."
            )
            self.btn_preview.setText("① Ghép && Kiểm tra")
            self.btn_preview.setToolTip(
                "Tự đối soát File Excel TK/MK với Thư mục file kê khai theo Mã hồ sơ → ghép vào DU_LIEU "
                "và nạp thẳng hàng đợi Nhập liệu (KHÔNG chạy bước Lấy/Đổi MK)."
            )
            self.lbl_src_hint.setText("Tự ghép Excel TK/MK + file kê khai vào DU_LIEU rồi nạp hàng đợi (bỏ qua bước đổi MK).")
        else:
            self.btn_create_tpl.setToolTip(
                "Tạo file Excel mẫu cho Chế độ 1 & 3 (Lấy/Đổi MK & Toàn trình): tô màu xanh dương B–D và vàng kem F, H, J (để trắng G, I cho tool tự lấy MK)."
            )
            self.btn_preview.setText("① Kiểm tra hàng đợi")
            self.btn_preview.setToolTip("Quét & kiểm tra toàn bộ thư mục con trong DU_LIEU trước khi chạy")
            self.lbl_src_hint.setText("Đọc trực tiếp các thư mục con chuẩn (thong_tin.txt + 1 file .xlsx) trong DU_LIEU.")
        self.btn_preview.updateGeometry()
        self.bar_mode2.updateGeometry()

        self._update_guide_banner()

    def _set_mode(self, mode: AppMode) -> None:
        if self._is_busy:
            self._mode_buttons[self._current_mode].setChecked(True)
            return
        self._current_mode = mode
        self._mode_buttons[mode].setChecked(True)

        is_m1 = mode == AppMode.ACCOUNT_SETUP
        is_m2 = mode == AppMode.DATA_ENTRY
        self._sync_input_visibility()

        if is_m1:
            self._configure_account_table_headers()
            if self.ed_acc_excel.text().strip() and Path(self.ed_acc_excel.text().strip()).exists():
                self._reload_account_excel_table()
            else:
                self.table.setRowCount(0)
                self.lbl_stats.setText("Chế độ 1 (Lấy & đổi TK/MK): Chọn File Excel tài khoản (.xlsx) hoặc bấm '+ Tạo Excel mẫu'.")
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
                        self.lbl_stats.setText(
                            "Chế độ 2 (Nhập liệu · Từ Excel TK/MK): Chọn File Excel TK + Thư mục file kê khai rồi bấm '① Ghép & Kiểm tra'."
                        )
                    else:
                        self.lbl_stats.setText("Chế độ 2 (Nhập liệu): Bấm '① Kiểm tra hàng đợi' để bắt đầu.")
                else:
                    self.lbl_stats.setText("Chế độ 3 (Toàn trình): Chọn File Excel tài khoản + Thư mục Excel kê khai rồi bấm '② Chạy Toàn trình'.")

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

        src_lbl = (
            "Excel TK/MK + Thư mục file kê khai (tự ghép vào thư mục tạm, không đổi MK)"
            if src_clean == "EXCEL"
            else "Thư mục DU_LIEU chuẩn"
        )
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
        elif self._current_mode == AppMode.DATA_ENTRY and not self._validated_units:
            if src_clean == "EXCEL":
                self.lbl_stats.setText(
                    "Chế độ 2 (Nhập liệu · Từ Excel TK/MK): Chọn File Excel TK + Thư mục file kê khai rồi bấm '① Ghép & Kiểm tra'."
                )
            else:
                self.lbl_stats.setText("Chế độ 2 (Nhập liệu): Bấm '① Kiểm tra hàng đợi' để bắt đầu.")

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

        self._sync_input_visibility()

        self._collect_config()
        mode_txt = (
            "3 CẤP (2 TK Bí thư: Cấp trên trả về + Cấp dưới trả/duyệt/đóng gói + 1 TK Nhập liệu, file .txt 4 dòng)"
            if levels == 3
            else "2 CẤP (1 TK Bí thư + 1 TK Nhập liệu, file .txt 3 dòng)"
        )
        if emit_log and changed:
            self.bridge.log_signal.emit("INFO", f"[Cấu hình] Đã chuyển sang chế độ: {mode_txt}.")
        if changed:
            self._queue_manager = None
        if self._current_mode == AppMode.ACCOUNT_SETUP:
            self._reload_account_excel_table()
        elif changed and self._validated_units:
            # Invalidate cached pre-validated units so 3-line vs 4-line validation is always enforced!
            self._validated_units.clear()
            self._preview_issues.clear()
            self._update_queue_selection_buttons()
            btn_name = (
                "① Ghép & Kiểm tra"
                if (self._current_mode == AppMode.DATA_ENTRY and self._data_entry_source == "EXCEL")
                else "① Kiểm tra hàng đợi"
            )
            self.lbl_stats.setText(
                f"Đã đổi sang {mode_txt}. Bấm '{btn_name}' để xác nhận lại đầu vào."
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
        is_m2 = self._current_mode == AppMode.DATA_ENTRY
        tpl_mode = "DATA_ENTRY" if is_m2 else "ACCOUNT_SETUP"
        default_name = (
            "VTVL_Mau_NhapLieu_CD2.xlsx" if is_m2 else "VTVL_Mau_DoiMK_ToanTrinh_CD1_3.xlsx"
        )
        mode_desc = (
            "Chế độ 2 — Nhập liệu (tô màu B–D & F–I, để trắng cột J)"
            if is_m2
            else "Chế độ 1 & 3 — Lấy/Đổi MK & Toàn trình (tô màu B–D & F, H, J; để trắng G, I)"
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
                f"Đã tạo thành công file Excel mẫu ({mode_desc}) tại:\n{dest}\n\n"
                f"Bạn có muốn mở file để điền dữ liệu vào các ô TÔ MÀU ngay không?\n"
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

    def _append_log(self, level: str, message: str) -> None:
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
        """Validate 3-tier Upper Secretary credential line upfront BEFORE starting long workflows."""
        if cfg.hierarchy_levels != 3:
            return True
        raw_up = (cfg.upper_secretary_line or "").strip()
        if not raw_up:
            QMessageBox.warning(
                self,
                "Thiếu TK Bí thư Cấp trên (3 cấp)",
                "Bạn đang chọn loại '3 cấp (2 Bí thư)'. Vui lòng điền 1 dòng 'TK_bi_thu_cap_tren | MatKhau' "
                "vào ô TK Bí thư Cấp trên trước khi chạy.",
            )
            return False
        try:
            parse_credentials_line(raw_up, "TK Bí thư Cấp trên (3 cấp)")
        except Exception as exc:
            QMessageBox.warning(self, "Sai định dạng TK Bí thư Cấp trên", str(exc))
            return False
        return True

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
        self.lbl_stats.setText(
            f"Sheet '{sheet_name}' | Tổng dòng: {total} | Đổi MK ĐV xong: {kk_done}/{total} | "
            f"Đổi MK BT xong: {bt_done}/{total} | Lỗi/Cảnh báo: {err_cnt}"
        )
        self._apply_table_filter()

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
        self.lbl_stats.setText("Đang đối soát Mã hồ sơ và ghép file Excel kê khai vào thư mục ghép tạm...")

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
        if batch_issues:
            details.append(
                f"\n• Lỗi kiểm tra Excel ({len(batch_issues)}): "
                + "; ".join(f"[{i.folder_name}] {i.message}" for i in batch_issues[:4])
            )

        if self._current_mode in (AppMode.DATA_ENTRY, AppMode.FULL_PIPELINE) and report.matched:
            staging_dir = (self.ed_data_dir_adv.text().strip() or str(get_app_base_dir() / "DU_LIEU_GHEP"))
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

                # ---- PHASE 2.5: Match unordered Excels & materialize dedicated DU_LIEU_GHEP (PA1) ----
                self.bridge.status_label_signal.emit("Toàn trình: Đang đối soát & ghép file Excel kê khai vào thư mục tạm...")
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
                    staging_dir,
                    logger=logger,
                    hierarchy_levels=cfg.hierarchy_levels,
                    upper_secretary_line=cfg.upper_secretary_line,
                )
                matched_folder_names = {p.name for p in materialized_folders}

                # ---- PHASE 3: Validate & run VTVL declaration workflow sequentially (ONLY this batch!) ----
                self.bridge.status_label_signal.emit(
                    f"Toàn trình — Pha 3: Đang chạy Nhập liệu tuần tự cho {len(materialized_folders)} đơn vị khớp..."
                )
                all_valid, val_issues = validate_all_folders(
                    staging_dir,
                    expected_period=cfg.period_label,
                    hierarchy_levels=cfg.hierarchy_levels,
                )
                batch_units = [u for u in all_valid if u.folder_name in matched_folder_names]
                batch_issues = [i for i in val_issues if i.folder_name in matched_folder_names]
                if not batch_units:
                    issue_txt = "; ".join(f"[{i.folder_name}] {i.message}" for i in batch_issues[:5])
                    self.bridge.finished_signal.emit(
                        False,
                        f"Các thư mục ghép ra chưa đạt kiểm tra đầu vào: {issue_txt}",
                    )
                    return

                du_root = Path(staging_dir)
                other_folders = {
                    p.name for p in du_root.iterdir()
                    if p.is_dir() and p.name not in matched_folder_names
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
    # MODE 2: Data-Entry Workflow (Supports BOTH standard DU_LIEU folder AND Excel TK/MK + file folder)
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

    def _on_preview_queue_from_excel(self) -> None:
        """Mode 2 (Excel source): Reconcile Account Excel + unordered declaration folder -> materialize into DU_LIEU
        -> validate ONLY the matched batch and load straight into the Data-Entry queue (skips password setup).
        """
        excel_path = self._require_valid_account_excel()
        if not excel_path:
            return
        src_dir = self.ed_excel_src_dir.text().strip()
        if not src_dir or not Path(src_dir).exists():
            QMessageBox.warning(
                self,
                "Chưa chọn thư mục Excel kê khai",
                "Vui lòng chọn thư mục chứa các file Excel kê khai lộn xộn (tên file có mã CP-..., QH-..., Đ-...).",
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
        self.lbl_stats.setText("Đang đối soát Excel TK/MK với thư mục kê khai & ghép hàng đợi vào thư mục tạm...")

        def _worker():
            try:
                logger.info(
                    "[Chế độ 2 · Excel] Bắt đầu đối soát '%s' với '%s' (loại %d cấp, lọc xã: '%s')...",
                    Path(excel_path).name,
                    src_dir,
                    cfg.hierarchy_levels,
                    cfg.filter_ward or "Tất cả",
                )
                report = reconcile_accounts_with_excels(
                    account_excel_path=excel_path,
                    excel_source_dir=src_dir,
                    use_secretary=True,
                    filter_ward=cfg.filter_ward,
                    logger=logger,
                )
                report_xlsx = Path(cfg.report_root_dir) / "doi_soat_ghep_file.xlsx"
                export_match_report_xlsx(report, report_xlsx)
                logger.info("[Chế độ 2 · Excel] %s (báo cáo: %s)", report.summary_text, report_xlsx.name)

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
                    staging_dir,
                    expected_period=cfg.period_label,
                    hierarchy_levels=cfg.hierarchy_levels,
                )
                batch_valid = [u for u in all_valid if u.folder_name in matched_names]
                batch_issues = [i for i in all_issues if i.folder_name in matched_names]

                # Exclude any unrelated pre-existing folders inside DU_LIEU_GHEP so only this Excel batch runs
                du_root = Path(staging_dir)
                other_folders = {
                    p.name for p in du_root.iterdir()
                    if p.is_dir() and p.name not in matched_names
                } if du_root.exists() else set()

                for u in batch_valid:
                    self._state_manager.ensure_unit(u)

                self.bridge.preview_excel_done_signal.emit(
                    batch_valid, batch_issues, report, str(report_xlsx), "", other_folders
                )
            except Exception as exc:
                logger.exception("Lỗi ghép & kiểm tra hàng đợi từ Excel: %s", exc)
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
                f"Tổng quan đối soát: {report.summary_text}\n"
                f"Báo cáo chi tiết: {report_xlsx}\n\n"
                f"Kiểm tra lại cột Mã hồ sơ, mật khẩu trong file Excel TK/MK hoặc tên file .xlsx trong thư mục kê khai.",
            )
            return

        unmatched_notes = []
        if report.missing_excel:
            unmatched_notes.append(
                f"• Thiếu file Excel ({len(report.missing_excel)}): "
                + ", ".join(x.doc_code for x in report.missing_excel[:8])
            )
        if report.duplicate_excel:
            unmatched_notes.append(
                f"• Trùng ≥2 file Excel ({len(report.duplicate_excel)}): "
                + ", ".join(x.doc_code for x in report.duplicate_excel[:8])
            )
        if report.missing_doc_code or report.missing_credentials:
            unmatched_notes.append(
                f"• Thiếu Mã hồ sơ ({len(report.missing_doc_code)}) / Thiếu TK-MK ({len(report.missing_credentials)})"
            )
        if issues:
            unmatched_notes.append(
                f"• Lỗi kiểm tra Excel/đầu vào ({len(issues)}): "
                + "; ".join(f"[{i.folder_name}] {i.message}" for i in issues[:4])
            )

        if unmatched_notes:
            can_run = len(valid_units) > 0 and (not issues or self.chk_continue_on_error.isChecked())
            self.btn_start.setEnabled(can_run)
            QMessageBox.warning(
                self,
                f"Đã ghép {len(valid_units)} đơn vị hợp lệ (có mục bỏ qua/cảnh báo)",
                f"Tổng quan đối soát: {report.summary_text}\n"
                f"Hợp lệ sẵn sàng chạy nhập liệu: {len(valid_units)} đơn vị\n"
                f"Báo cáo chi tiết: {report_xlsx}\n\n"
                + "\n".join(unmatched_notes)
                + ("\n\nBạn có thể bấm '▶ ② Bắt đầu / Tiếp tục' để chạy ngay các đơn vị hợp lệ." if can_run else ""),
            )
            return

        self.btn_start.setEnabled(len(valid_units) > 0)
        self.bridge.log_signal.emit(
            "INFO",
            f"[Chế độ 2 · Excel] Ghép & kiểm tra ĐẠT 100%: {len(valid_units)} đơn vị sẵn sàng chạy nhập liệu! "
            f"(Báo cáo đối soát: {Path(report_xlsx).name})",
        )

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
                    f"{detail_lines}\n\nBạn có thể bấm '▶ ② Bắt đầu / Tiếp tục' để xử lý {len(valid_units)} đơn vị hợp lệ.",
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
        active_root = self._active_queue_data_dir(cfg)
        if self._validated_units and self._validated_data_root and self._validated_data_root != active_root:
            self._validated_units = []
            self._excluded_folders.clear()
        self._init_managers(data_root_override=active_root)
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
        self.btn_src_folder.setEnabled(en)
        self.btn_src_excel.setEnabled(en)
        self.chk_pipeline_parallel.setEnabled(en)
        self.ed_upper_secretary.setEnabled(en)
        self.ed_admin_user.setEnabled(en)
        self.ed_admin_pass.setEnabled(en)
        self.btn_toggle_admin_pass.setEnabled(en)
        self.btn_pick_acc.setEnabled(en)
        self.btn_create_tpl.setEnabled(en)
        self.btn_pick_excel_src.setEnabled(en)
        self.btn_pick_data.setEnabled(en)
        self.btn_pick_data_adv.setEnabled(en)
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
    # GitHub Releases Auto-Updater (NEVER updates while running; auto-closes & relaunches)
    # ------------------------------------------------------------------
    def _on_check_update(self) -> None:
        if self._is_work_active():
            QMessageBox.warning(
                self,
                "Không thể cập nhật khi đang chạy",
                "Đang có tiến trình chạy trong tool. Vui lòng chờ chạy xong hoặc bấm DỪNG KHẨN CẤP "
                "trước khi cập nhật phần mềm.",
            )
            return
        self._updating_now = True
        self._set_controls_running(True)
        self.btn_stop.setEnabled(False)
        self.lbl_stats.setText(f"Đang kiểm tra bản cập nhật mới từ GitHub (hiện tại: v{APP_VERSION})...")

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
            f"• Sau khi tải xong, phần mềm sẽ TỰ ĐỘNG TẮT hoàn toàn, cài bản mới rồi TỰ MỞ LẠI.\n"
            f"• Thư mục DU_LIEU, BAO_CAO và cấu hình config.json được giữ nguyên 100%.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            self._updating_now = False
            self._set_controls_running(False)
            self.lbl_stats.setText(f"Có bản cập nhật mới {release.tag_name} (chưa cài đặt).")
            return

        # Re-verify no workflow started before downloading
        if (
            (self._engine is not None and self._engine.is_running)
            or (self._account_engine is not None and self._account_engine.is_running)
            or (self._worker_thread is not None and self._worker_thread.is_alive())
        ):
            self._updating_now = False
            self._set_controls_running(False)
            QMessageBox.warning(
                self,
                "Không thể cập nhật khi đang chạy",
                "Phát hiện có tác vụ đang chạy. Vui lòng chờ chạy xong trước khi cập nhật.",
            )
            return

        self.progress.setValue(0)
        self.lbl_stats.setText(f"Đang tải bản cập nhật {release.tag_name} từ GitHub (vui lòng không tắt máy)...")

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

        # Double-check NO active job before triggering shutdown + external updater
        if (
            (self._engine is not None and self._engine.is_running)
            or (self._account_engine is not None and self._account_engine.is_running)
            or (self._worker_thread is not None and self._worker_thread.is_alive())
        ):
            self._updating_now = False
            self._set_controls_running(False)
            QMessageBox.warning(
                self,
                "Đã hủy cài đặt cập nhật",
                "Không thể cập nhật khi có tác vụ đang chạy. Hãy chờ chạy xong rồi bấm Cập nhật lại.",
            )
            return

        try:
            # Persist current UI settings & close any idle browser handles cleanly before exit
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
            self.lbl_stats.setText("Đã tải xong! Đang tự động đóng phần mềm để cài bản mới và mở lại...")
            QApplication.processEvents()

            launch_self_update_and_exit_script(payload_root, is_frozen=is_frozen, spawn_updater=True)
        except Exception as exc:
            self._updating_now = False
            self._set_controls_running(False)
            QMessageBox.critical(self, "Lỗi cài đặt cập nhật", str(exc))
            return

        # IMPORTANT: Do NOT open any blocking QMessageBox here!
        # Shut down immediately so the external updater script sees our PID exit cleanly,
        # installs the update without file-lock errors, and automatically launches the new version.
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
