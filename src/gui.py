"""PySide6 Windows GUI for VTVL Automation Tool."""
import os
import threading
from pathlib import Path
from typing import List, Optional

from PySide6.QtCore import QObject, Qt, Signal
from PySide6.QtGui import QColor, QFont, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QFileDialog,
    QFormLayout,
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

from .config_manager import load_config, save_config
from .constants import APP_TITLE, APP_VERSION, STEP_DISPLAY_NAMES, UnitStatus, WorkflowStep, get_app_base_dir
from .desktop_driver import VTVLDesktopDriver
from .logger_setup import setup_logger
from .models import RunConfig, UnitInput, UnitState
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


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_TITLE} (v{APP_VERSION})")
        self.resize(1380, 860)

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

        self._validated_units: List[UnitInput] = []
        self._preview_issues: list = []
        self._excluded_folders: set = set()
        self._state_manager: Optional[StateManager] = None
        self._report_manager: Optional[ReportManager] = None
        self._queue_manager: Optional[QueueManager] = None
        self._engine: Optional[WorkflowEngine] = None
        self._worker_thread: Optional[threading.Thread] = None

        self._build_ui()
        self._load_config_into_ui()

        # Emergency stop global hotkey Ctrl+Shift+Q
        shortcut = QShortcut(QKeySequence("Ctrl+Shift+Q"), self)
        shortcut.activated.connect(self._on_emergency_stop)

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(10, 10, 10, 10)
        root_layout.setSpacing(8)

        # ---- Top Config Group ----
        cfg_box = QGroupBox("Cấu hình thư mục & tham số vận hành")
        cfg_grid = QHBoxLayout(cfg_box)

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
        self.chk_use_secretary = QCheckBox("Dùng TK Bí thư (chạy Web)")
        self.chk_use_secretary.setToolTip(
            "Tích (mặc định): file .txt gồm 3 dòng (TK|MK Bí thư, TK|MK nhập liệu, Mã đơn vị) -> chạy đủ 10 bước Web + App.\n"
            "Bỏ tích: file .txt gồm 2 dòng (TK|MK nhập liệu, Mã đơn vị) -> chỉ nhập liệu & giao nộp trên Desktop App, không mở Web."
        )
        self.chk_chrome = QCheckBox("Dùng Google Chrome cài sẵn")
        self.chk_headless = QCheckBox("Chạy ẩn trình duyệt Web")
        self.chk_continue_on_error = QCheckBox("Đơn vị lỗi → ghi log, chuyển đơn vị khác")
        opts_row.addWidget(self.chk_use_secretary)
        opts_row.addWidget(self.chk_chrome)
        opts_row.addWidget(self.chk_headless)
        opts_row.addWidget(self.chk_continue_on_error)
        opts_row.addStretch()
        right_form.addRow("Tùy chọn chạy:", opts_row)

        cfg_grid.addLayout(left_form, 1)
        cfg_grid.addLayout(right_form, 1)
        root_layout.addWidget(cfg_box)

        # ---- Action Bar ----
        action_row = QHBoxLayout()
        self.btn_preview = QPushButton("1. Xem trước & Kiểm tra hàng đợi")
        self.btn_preview.setMinimumHeight(36)
        self.btn_preview.clicked.connect(self._on_preview_queue)

        self.btn_start = QPushButton("2. Bắt đầu / Tiếp tục chạy")
        self.btn_start.setMinimumHeight(36)
        self.btn_start.setEnabled(False)
        self.btn_start.setStyleSheet("QPushButton { background-color: #1B6B3A; color: white; font-weight: bold; padding: 0 14px; } QPushButton:disabled { background-color: #9EB5A7; }")
        self.btn_start.clicked.connect(self._on_start_run)

        self.btn_run_selected = QPushButton("Chạy đơn vị đang chọn")
        self.btn_run_selected.setMinimumHeight(36)
        self.btn_run_selected.setEnabled(False)
        self.btn_run_selected.setStyleSheet("QPushButton { background-color: #1565C0; color: white; font-weight: bold; padding: 0 12px; } QPushButton:disabled { background-color: #9BB5D1; }")
        self.btn_run_selected.clicked.connect(self._on_run_selected)

        self.btn_remove_selected = QPushButton("Xóa khỏi hàng đợi")
        self.btn_remove_selected.setMinimumHeight(36)
        self.btn_remove_selected.setEnabled(False)
        self.btn_remove_selected.setStyleSheet("QPushButton { background-color: #B26A00; color: white; font-weight: bold; padding: 0 12px; } QPushButton:disabled { background-color: #D2BA96; }")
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

        self.btn_update = QPushButton("Cập nhật phần mềm")
        self.btn_update.setMinimumHeight(36)
        self.btn_update.setStyleSheet("QPushButton { background-color: #00695C; color: white; font-weight: bold; padding: 0 12px; } QPushButton:disabled { background-color: #8FB8B2; }")
        self.btn_update.clicked.connect(self._on_check_update)

        self.btn_stop = QPushButton("DỪNG KHẨN CẤP (Ctrl+Shift+Q)")
        self.btn_stop.setMinimumHeight(36)
        self.btn_stop.setEnabled(False)
        self.btn_stop.setStyleSheet("QPushButton { background-color: #C62828; color: white; font-weight: bold; padding: 0 16px; } QPushButton:disabled { background-color: #D9A0A0; }")
        self.btn_stop.clicked.connect(self._on_emergency_stop)

        for b in [
            self.btn_preview,
            self.btn_start,
            self.btn_run_selected,
            self.btn_remove_selected,
            self.btn_rescan,
            self.btn_health,
            self.btn_open_report,
            self.btn_update,
        ]:
            action_row.addWidget(b)
        action_row.addStretch()
        action_row.addWidget(self.btn_stop)
        root_layout.addLayout(action_row)

        # ---- Progress & KPI Summary ----
        kpi_row = QHBoxLayout()
        self.lbl_stats = QLabel("Chưa kiểm tra hàng đợi. Bấm '1. Xem trước & Kiểm tra hàng đợi' để bắt đầu.")
        self.lbl_stats.setStyleSheet("font-weight: bold; color: #1F4E78;")
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedWidth(260)
        kpi_row.addWidget(self.lbl_stats, 1)
        kpi_row.addWidget(self.progress)
        root_layout.addLayout(kpi_row)

        # ---- Splitter: Queue Table (Top) + Live Logs (Bottom) ----
        splitter = QSplitter(Qt.Orientation.Vertical)

        self.table = QTableWidget(0, 11)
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
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setColumnWidth(0, 48)
        self.table.setColumnWidth(1, 130)
        self.table.setColumnWidth(2, 165)
        self.table.setColumnWidth(3, 220)
        self.table.setColumnWidth(4, 210)
        self.table.setColumnWidth(5, 135)
        self.table.setColumnWidth(6, 210)
        self.table.setColumnWidth(7, 115)
        self.table.setColumnWidth(8, 120)
        self.table.setColumnWidth(9, 190)

        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMaximumBlockCount(4000)
        self.log_box.setFont(QFont("Consolas", 9))

        splitter.addWidget(self.table)
        splitter.addWidget(self.log_box)
        splitter.setSizes([470, 220])
        root_layout.addWidget(splitter, 1)

    @staticmethod
    def _hbox(*widgets) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(0, 0, 0, 0)
        for item in widgets:
            lay.addWidget(item)
        return w

    def _pick_dir(self, line_edit: QLineEdit, title: str) -> None:
        chosen = QFileDialog.getExistingDirectory(self, title, line_edit.text() or str(Path.home()))
        if chosen:
            line_edit.setText(chosen)

    def _pick_exe(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Chọn vtvl-desktop.exe", self.ed_desktop_exe.text(), "Executable (*.exe)"
        )
        if chosen:
            self.ed_desktop_exe.setText(chosen)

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
        self.chk_use_secretary.setChecked(self.config.use_secretary_account)
        self.chk_chrome.setChecked(self.config.use_installed_chrome)
        self.chk_headless.setChecked(self.config.headless_web)
        self.chk_continue_on_error.setChecked(self.config.continue_on_unit_error)

    def _collect_config(self) -> RunConfig:
        cfg = RunConfig(
            data_root_dir=self.ed_data_dir.text().strip(),
            report_root_dir=self.ed_report_dir.text().strip(),
            web_url=self.ed_web_url.text().strip(),
            desktop_exe_path=self.ed_desktop_exe.text().strip(),
            period_label=self.ed_period.text().strip(),
            return_reason=self.ed_reason.text().strip(),
            explanation_text=self.ed_reason.text().strip(),
            cdp_port=self.sp_cdp.value(),
            action_timeout_sec=self.sp_timeout.value(),
            max_retries=self.sp_retries.value(),
            folder_stability_sec=self.sp_stability.value(),
            headless_web=self.chk_headless.isChecked(),
            use_installed_chrome=self.chk_chrome.isChecked(),
            continue_on_unit_error=self.chk_continue_on_error.isChecked(),
            use_secretary_account=self.chk_use_secretary.isChecked(),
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
            require_secretary=cfg.use_secretary_account,
        )

    def _on_preview_queue(self) -> None:
        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None and self._state_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self._excluded_folders.clear()
        self.btn_preview.setEnabled(False)
        self.btn_start.setEnabled(False)
        self.btn_run_selected.setEnabled(False)
        self.btn_remove_selected.setEnabled(False)
        self.btn_health.setEnabled(False)
        self.lbl_stats.setText("Đang quét và kiểm tra toàn bộ thư mục DU_LIEU... Vui lòng chờ...")

        def _worker():
            try:
                mode_lbl = "3 dòng (có TK Bí thư + Web)" if cfg.use_secretary_account else "2 dòng (chỉ nhập liệu Desktop App, không mở Web)"
                logger.info(f"Đang quét và kiểm tra toàn bộ thư mục con tại: {cfg.data_root_dir} [Chế độ: {mode_lbl}]")
                valid_units, issues = validate_all_folders(
                    cfg.data_root_dir,
                    expected_period=cfg.period_label,
                    require_secretary=cfg.use_secretary_account,
                )
                for u in valid_units:
                    self._state_manager.ensure_unit(u)
                self.bridge.preview_done_signal.emit(valid_units, issues)
            except Exception as exc:
                logger.error(f"Lỗi khi kiểm tra hàng đợi: {exc}")
                self.bridge.preview_done_signal.emit([], [])

        threading.Thread(target=_worker, daemon=True).start()

    def _on_preview_done(self, valid_units: List[UnitInput], issues: list) -> None:
        self.btn_preview.setEnabled(True)
        self.btn_health.setEnabled(True)
        self._validated_units = valid_units
        self._preview_issues = issues
        self._render_preview_table(valid_units, issues)
        self.btn_run_selected.setEnabled(len(valid_units) > 0)
        self.btn_remove_selected.setEnabled((len(valid_units) + len(issues)) > 0)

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
            self.bridge.log_signal.emit("INFO", f"Kiểm tra đầu vào ĐẠT 100%: {len(valid_units)} đơn vị hợp lệ sẵn sàng trong hàng đợi.")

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
        if not self._state_manager:
            return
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
        if self._engine and self._engine.is_running:
            return
        cfg = self._collect_config()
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
        """Return ordered list of (row_idx, folder_name, unit_code) for selected rows on the table."""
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
        if self._engine and self._engine.is_running:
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
                "Các dòng bạn chọn đều đang lỗi đầu vào (hoặc chưa quét hàng đợi). Hãy bấm '1. Xem trước & Kiểm tra hàng đợi' trước.",
            )
            return

        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager and self._state_manager and self._queue_manager

        # Let user choose: auto-resume from failed/pending step (default), reset from Step 1,
        # OR start directly from any specific step (for units half-done manually by hand!).
        if cfg.use_secretary_account:
            start_modes = [
                ("Tự động tiếp tục từ bước dở dang (Mặc định)", None),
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
        else:
            start_modes = [
                ("Tự động tiếp tục từ bước dở dang (Mặc định — chỉ Desktop App)", None),
                ("Bước 1: Chạy lại từ đầu trên App (Bước 1 → 3 → 4 → 5 → 6 → 7 → 8)", WorkflowStep.STEP_1_VALIDATE),
                ("Bước 3: Đăng nhập & Đồng bộ Desktop App", WorkflowStep.STEP_3_DESKTOP_LOGIN),
                ("Bước 5: Xóa dữ liệu cũ → Nhập Excel → Kiểm tra → Giao nộp", WorkflowStep.STEP_5_DESKTOP_DELETE),
                ("Bước 6: Nhập file Excel → Kiểm tra → Giao nộp (đã tự xóa dữ liệu cũ)", WorkflowStep.STEP_6_DESKTOP_IMPORT),
                ("Bước 7: Kiểm tra dữ liệu → Giao nộp (đã tự nhập Excel)", WorkflowStep.STEP_7_DESKTOP_VERIFY),
                ("Bước 8: Chỉ Giao nộp hồ sơ (đã tự kiểm tra)", WorkflowStep.STEP_8_DESKTOP_SUBMIT),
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
            # Auto-resume mode: if any selected unit was already COMPLETED, ask whether to re-run from Step 1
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
            logger.warning(f"Bỏ qua {len(skipped_invalid)} dòng lỗi không hợp lệ trong lựa chọn: {', '.join(skipped_invalid)}")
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
            kwargs={
                "prevalidated_units": chosen,
                "auto_watch_new_folders": False,
            },
            daemon=True,
        )
        self._worker_thread.start()

    def _on_remove_selected(self) -> None:
        if self._engine and self._engine.is_running:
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

        has_valid = len(self._validated_units) > 0
        self.btn_start.setEnabled(has_valid)
        self.btn_run_selected.setEnabled(has_valid)
        self.btn_remove_selected.setEnabled(self.table.rowCount() > 0)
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
        self.btn_preview.setEnabled(not running)
        self.btn_start.setEnabled((not running) and len(self._validated_units) > 0)
        self.btn_run_selected.setEnabled((not running) and len(self._validated_units) > 0)
        self.btn_remove_selected.setEnabled((not running) and self.table.rowCount() > 0)
        self.btn_health.setEnabled(not running)
        self.btn_update.setEnabled(not running)
        self.btn_stop.setEnabled(running)

    def _on_health_check(self) -> None:
        cfg = self._collect_config()
        self._init_managers()
        assert self._report_manager is not None
        logger = setup_logger(self._report_manager.log_file, gui_callback=self.bridge.log_signal.emit)

        self.btn_health.setEnabled(False)
        self.btn_preview.setEnabled(False)
        self.lbl_stats.setText("Đang kiểm tra kết nối Web & Desktop App (không đơ giao diện)...")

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
        self.btn_health.setEnabled(True)
        self.btn_preview.setEnabled(True)
        self.lbl_stats.setText("Đã hoàn tất kiểm tra kết nối Web & Desktop App.")
        QMessageBox.information(self, "Kết quả kiểm tra kết nối", result_text)

    def _on_open_report_dir(self) -> None:
        path = Path(self.ed_report_dir.text().strip())
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(str(path))

    def _on_check_update(self) -> None:
        if self._engine and self._engine.is_running:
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
