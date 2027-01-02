"""Clean pastel-pink dialogs for VTVL Auto Tool v2.4.0:
  - SettingsDialog: 2-tab settings modal (Chung & Kết nối | TK Quản trị & Đổi MK)
  - Mode1RunSelectedDialog: Scope picker to re-run selected Mode 1 rows (even SUCCESS rows)
  - ManualUnitDialog: Quick manual unit entry/override for Mode 2 (+ auto-scan Excel by doc_code)
"""
from __future__ import annotations

from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .constants import get_app_base_dir
from .manual_unit_helper import (
    create_or_update_manual_unit,
    extract_doc_code_from_excel_filename,
)
from .models import UnitInput


DIALOG_PASTEL_STYLE = """
QDialog {
    background-color: #FFF9FB;
    font-family: 'Segoe UI', 'Arial', sans-serif;
    font-size: 9.5pt;
    color: #2D1E27;
}
QTabWidget::pane {
    background-color: #FFFFFF;
    border: 1px solid #F3D1DF;
    border-radius: 8px;
    padding: 8px;
}
QTabBar::tab {
    background-color: #FFF0F6;
    color: #6B2948;
    border: 1px solid #F3D1DF;
    border-bottom: none;
    border-top-left-radius: 7px;
    border-top-right-radius: 7px;
    padding: 6px 14px;
    margin-right: 4px;
    font-weight: 600;
}
QTabBar::tab:selected {
    background-color: #FFFFFF;
    color: #831843;
    border-color: #EE9FC0;
}
QFrame#infoBanner {
    background-color: #FFF2F7;
    border: 1px solid #F4C8DA;
    border-left: 3.5px solid #E887B0;
    border-radius: 6px;
}
QLineEdit, QSpinBox {
    background-color: #FFFFFF;
    border: 1px solid #E9CAD8;
    border-radius: 6px;
    padding: 5px 8px;
    min-height: 22px;
    color: #2D1E27;
}
QLineEdit:focus, QSpinBox:focus {
    border: 1.5px solid #E685AE;
}
QPushButton {
    background-color: #FFF2F7;
    border: 1px solid #F1C4D7;
    border-radius: 6px;
    padding: 6px 12px;
    color: #6B1E40;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #FCE3EE;
    border-color: #E896B8;
}
QPushButton#primaryBtn {
    background-color: #F7C2D9;
    border: 1.5px solid #E685AE;
    color: #6E133A;
    font-weight: bold;
    padding: 7px 16px;
}
QPushButton#primaryBtn:hover {
    background-color: #F4B0CE;
}
QRadioButton {
    spacing: 8px;
    padding: 4px 2px;
    color: #2D1E27;
}
QCheckBox {
    spacing: 6px;
    color: #2D1E27;
}
"""


def _hbox(*widgets) -> QWidget:
    w = QWidget()
    lay = QHBoxLayout(w)
    lay.setContentsMargins(0, 0, 0, 0)
    lay.setSpacing(6)
    for item in widgets:
        lay.addWidget(item)
    return w


class SettingsDialog(QDialog):
    """Unified 2-tab Settings dialog keeping secondary configuration neatly tucked away."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Cài đặt hệ thống — VTVL Auto Tool")
        self.resize(770, 480)
        self.setStyleSheet(DIALOG_PASTEL_STYLE)

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        self.tabs = QTabWidget()

        # ---- Tab 1: Chung & Kết nối ----
        tab_general = QWidget()
        gen_form = QFormLayout(tab_general)
        gen_form.setContentsMargins(12, 10, 12, 10)
        gen_form.setSpacing(9)

        self.ed_period = QLineEdit()
        self.ed_period.setPlaceholderText("VD: Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026")
        gen_form.addRow("Kỳ kê khai:", self.ed_period)

        self.ed_data_dir_adv = QLineEdit()
        self.ed_data_dir_adv.setToolTip(
            "Thư mục ghép tạm riêng cho nguồn Excel TK/MK & Chế độ 3 Toàn trình "
            "(tách biệt hoàn toàn với thư mục DU_LIEU gốc)."
        )
        self.btn_pick_data_adv = QPushButton("Chọn...")
        self.btn_pick_data_adv.clicked.connect(
            lambda: self._pick_dir(self.ed_data_dir_adv, "Chọn thư mục ghép tạm DU_LIEU_GHEP")
        )
        gen_form.addRow("Thư mục ghép tạm (DU_LIEU_GHEP):", _hbox(self.ed_data_dir_adv, self.btn_pick_data_adv))

        self.ed_report_dir = QLineEdit()
        btn_pick_rep = QPushButton("Chọn...")
        btn_pick_rep.clicked.connect(lambda: self._pick_dir(self.ed_report_dir, "Chọn thư mục BAO_CAO"))
        gen_form.addRow("Thư mục BAO_CAO:", _hbox(self.ed_report_dir, btn_pick_rep))

        self.ed_desktop_exe = QLineEdit()
        btn_pick_exe = QPushButton("Chọn...")
        btn_pick_exe.clicked.connect(self._pick_exe)
        gen_form.addRow("File Kê khai VTVL (.exe):", _hbox(self.ed_desktop_exe, btn_pick_exe))

        self.ed_web_url = QLineEdit()
        gen_form.addRow("URL Cổng Web:", self.ed_web_url)

        self.ed_reason = QLineEdit()
        gen_form.addRow("Lý do trả lại / Giải trình:", self.ed_reason)

        nums_row = QHBoxLayout()
        nums_row.setSpacing(8)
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
        nums_row.addWidget(QLabel("Chờ file(s):"))
        nums_row.addWidget(self.sp_stability)
        nums_row.addWidget(QLabel("CDP:"))
        nums_row.addWidget(self.sp_cdp)
        nums_row.addStretch()
        gen_form.addRow("Tham số ổn định:", nums_row)

        web_opts = QHBoxLayout()
        web_opts.setSpacing(14)
        self.chk_chrome = QCheckBox("Dùng trình duyệt Chrome cài sẵn")
        self.chk_headless = QCheckBox("Chạy ẩn cửa sổ Web (chế độ tuần tự)")
        web_opts.addWidget(self.chk_chrome)
        web_opts.addWidget(self.chk_headless)
        web_opts.addStretch()
        gen_form.addRow("Trình duyệt Web:", web_opts)

        self.tabs.addTab(tab_general, "Chung && Kết nối")

        # ---- Tab 2: TK Quản trị & Tùy chọn Đổi MK ----
        tab_admin = QWidget()
        adm_lay = QVBoxLayout(tab_admin)
        adm_lay.setContentsMargins(12, 10, 12, 10)
        adm_lay.setSpacing(12)

        banner = QFrame()
        banner.setObjectName("infoBanner")
        b_lay = QVBoxLayout(banner)
        b_lay.setContentsMargins(10, 8, 10, 8)
        lbl_b = QLabel(
            "Tài khoản Quản trị dùng để tự động đăng nhập Chrome Quản trị khi chạy "
            "<b>Lấy MK tạm</b>, <b>Tự dò TK (F/K)</b> hoặc <b>Lấy Mã cơ quan (/to-chuc)</b>. "
            "Mật khẩu luôn được ẩn trong mọi file nhật ký."
        )
        lbl_b.setWordWrap(True)
        b_lay.addWidget(lbl_b)
        adm_lay.addWidget(banner)

        adm_form = QFormLayout()
        adm_form.setSpacing(10)

        self.ed_admin_user = QLineEdit()
        self.ed_admin_user.setPlaceholderText("Tên đăng nhập quản trị (để trống = tự đăng nhập tay)")
        adm_form.addRow("TK Quản trị:", self.ed_admin_user)

        self.ed_admin_pass = QLineEdit()
        self.ed_admin_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_admin_pass.setPlaceholderText("Mật khẩu quản trị (tự động ẩn trong log)")
        self.btn_toggle_admin_pass = QPushButton("👁")
        self.btn_toggle_admin_pass.setCheckable(True)
        self.btn_toggle_admin_pass.setFixedWidth(38)
        self.btn_toggle_admin_pass.setToolTip("Hiện / Ẩn mật khẩu quản trị")
        self.btn_toggle_admin_pass.toggled.connect(
            lambda checked: self.ed_admin_pass.setEchoMode(
                QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
            )
        )
        adm_form.addRow("MK Quản trị:", _hbox(self.ed_admin_pass, self.btn_toggle_admin_pass))
        adm_lay.addLayout(adm_form)

        sep = QFrame()
        sep.setFrameShape(QFrame.Shape.HLine)
        sep.setStyleSheet("color: #F3D1DF;")
        adm_lay.addWidget(sep)

        lbl_m1 = QLabel("<b>Tùy chọn Chế độ 1 (Lấy &amp; Đổi TK/MK) và Pha 1–2 Toàn trình:</b>")
        adm_lay.addWidget(lbl_m1)

        self.chk_acc_retry = QCheckBox("Chạy lại các dòng báo lỗi trước đó (Retry Failed)")
        self.chk_acc_dryrun = QCheckBox("Chạy thử không ghi đổi mật khẩu thật (Dry-run)")
        self.chk_must_change_reset = QCheckBox("Cấp lại MK tạm cho cả tài khoản đang ở trạng thái 'Phải đổi MK'")
        self.chk_must_change_reset.setToolTip(
            "Mặc định bỏ qua TK đang 'Phải đổi mật khẩu' để tránh ghi đè MK tạm đã lấy. "
            "Chỉ tích khi bạn muốn reset cấp MK tạm mới."
        )
        adm_lay.addWidget(self.chk_acc_retry)
        adm_lay.addWidget(self.chk_acc_dryrun)
        adm_lay.addWidget(self.chk_must_change_reset)
        adm_lay.addStretch()

        self.tabs.addTab(tab_admin, "TK Quản trị && Đổi MK")
        root.addWidget(self.tabs, 1)

        # Footer buttons
        foot = QHBoxLayout()
        foot.addStretch()
        btn_close = QPushButton("Đóng")
        btn_close.clicked.connect(self.reject)
        btn_save = QPushButton("✓ Lưu cài đặt")
        btn_save.setObjectName("primaryBtn")
        btn_save.clicked.connect(self.accept)
        foot.addWidget(btn_close)
        foot.addWidget(btn_save)
        root.addLayout(foot)

    def _pick_dir(self, ed: QLineEdit, title: str) -> None:
        chosen = QFileDialog.getExistingDirectory(self, title, ed.text() or str(get_app_base_dir()))
        if chosen:
            ed.setText(chosen)

    def _pick_exe(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Chọn vtvl-desktop.exe", self.ed_desktop_exe.text(), "Executable (*.exe)"
        )
        if chosen:
            self.ed_desktop_exe.setText(chosen)


class Mode1RunSelectedDialog(QDialog):
    """Compact scope picker for Mode 1 '▷ Chạy dòng chọn' (supports re-running SUCCESS rows!)."""

    def __init__(
        self,
        selected_rows_summary: Sequence[str],
        has_completed_rows: bool = False,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Chạy lại các dòng đang chọn — Chế độ 1")
        self.resize(620, 390)
        self.setStyleSheet(DIALOG_PASTEL_STYLE)

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        preview = ", ".join(selected_rows_summary[:5])
        if len(selected_rows_summary) > 5:
            preview += f" ... (+{len(selected_rows_summary) - 5} dòng khác)"

        banner = QFrame()
        banner.setObjectName("infoBanner")
        b_lay = QVBoxLayout(banner)
        b_lay.setContentsMargins(10, 8, 10, 8)
        extra_note = (
            "<br><i>Lưu ý: Trong lựa chọn có dòng đã hoàn thành (SUCCESS) — hệ thống sẽ tự đặt lại trạng thái "
            "của riêng các dòng này theo phạm vi bạn chọn bên dưới rồi chạy lại ngay.</i>"
            if has_completed_rows
            else ""
        )
        lbl = QLabel(
            f"<b>Đã chọn {len(selected_rows_summary)} dòng:</b> {preview}{extra_note}"
        )
        lbl.setWordWrap(True)
        lbl.setMinimumHeight(56 if has_completed_rows else 28)
        b_lay.addWidget(lbl)
        root.addWidget(banner)

        lbl_pick = QLabel("<b>Chọn phạm vi thao tác cho các dòng đã chọn:</b>")
        root.addWidget(lbl_pick)

        self._btn_group = QButtonGroup(self)
        self._options: List[Tuple[QRadioButton, str, str, bool]] = [
            (
                QRadioButton("Toàn bộ: Lấy MK tạm mới → Đổi MK cả Bí thư (Web) && Nhập liệu (App)"),
                "SETUP",
                "BOTH",
                False,
            ),
            (
                QRadioButton("Chỉ TK Bí thư: Lấy MK tạm mới → Đổi MK Bí thư trên Web"),
                "SETUP",
                "PHEDUYET_ONLY",
                False,
            ),
            (
                QRadioButton("Chỉ TK Nhập liệu: Lấy MK tạm mới → Đổi MK Nhập liệu trên App"),
                "SETUP",
                "KEKHAI_ONLY",
                False,
            ),
            (
                QRadioButton("Chỉ Đổi MK lại từ MK hiện có trong Excel (bỏ qua Pha 1 lấy MK tạm)"),
                "SETUP",
                "BOTH",
                True,
            ),
            (
                QRadioButton("Chỉ Tự dò lại tên TK (cột F / K) từ trang /nguoi-dung"),
                "RESOLVE",
                "BOTH",
                True,
            ),
        ]

        for idx, (rb, _act, _sc, _skip) in enumerate(self._options):
            self._btn_group.addButton(rb, idx)
            root.addWidget(rb)
        self._options[0][0].setChecked(True)

        root.addStretch()

        foot = QHBoxLayout()
        foot.addStretch()
        btn_cancel = QPushButton("Hủy")
        btn_cancel.clicked.connect(self.reject)
        btn_ok = QPushButton("▷ Chạy ngay")
        btn_ok.setObjectName("primaryBtn")
        btn_ok.clicked.connect(self.accept)
        foot.addWidget(btn_cancel)
        foot.addWidget(btn_ok)
        root.addLayout(foot)

    def selected_choice(self) -> Tuple[str, str, bool]:
        """Return `(action, account_scope, skip_temp_pwd)`."""
        idx = self._btn_group.checkedId()
        if 0 <= idx < len(self._options):
            _rb, act, sc, skip = self._options[idx]
            return act, sc, skip
        return "SETUP", "BOTH", False


class ManualUnitDialog(QDialog):
    """Compact pastel modal for Mode 2 '+ Thêm đơn vị thủ công'."""

    def __init__(
        self,
        target_root_dir: str,
        hierarchy_levels: int = 2,
        default_upper_secretary: str = "",
        auto_search_dirs: Sequence[str] = (),
        expected_period: str = "",
        account_excel_path: str = "",
        prefill_unit: Optional[UnitInput] = None,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("Thêm / Cập nhật đơn vị thủ công — Chế độ 2")
        self.resize(620, 420 if hierarchy_levels == 3 else 380)
        self.setStyleSheet(DIALOG_PASTEL_STYLE)

        self._target_root_dir = target_root_dir
        self._hierarchy_levels = 3 if int(hierarchy_levels) == 3 else 2
        self._auto_search_dirs = list(auto_search_dirs)
        self._expected_period = expected_period
        self._account_excel_path = (account_excel_path or "").strip()

        self.result_unit: Optional[UnitInput] = None
        self.synced_excel_rows: int = 0

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        banner = QFrame()
        banner.setObjectName("infoBanner")
        b_lay = QVBoxLayout(banner)
        b_lay.setContentsMargins(10, 8, 10, 8)
        lbl_b = QLabel(
            "Nhập trực tiếp TK/MK để thêm nhanh hoặc ghi đè 1 đơn vị vào hàng đợi <b>mà không cần mở Excel</b>. "
            "Ô <b>File Excel kê khai</b> có thể để trống — tool tự quét thư mục theo Mã hồ sơ."
        )
        lbl_b.setWordWrap(True)
        b_lay.addWidget(lbl_b)
        root.addWidget(banner)

        form = QFormLayout()
        form.setSpacing(8)

        self.ed_unit_code = QLineEdit()
        self.ed_unit_code.setPlaceholderText("VD: MT-T01X10369.00 (tự lấy từ tên file nếu chọn Excel trước)")
        form.addRow("Mã hồ sơ / Mã đơn vị:", self.ed_unit_code)

        # Optional 3-tier Upper Secretary line
        self.ed_upper_sec: Optional[QLineEdit] = None
        if self._hierarchy_levels == 3:
            self.ed_upper_sec = QLineEdit(default_upper_secretary)
            self.ed_upper_sec.setPlaceholderText("VD: pheduyet_tinh | MatKhauTinh123")
            form.addRow("TK | MK Bí thư Cấp trên:", self.ed_upper_sec)

        # Secretary credentials
        self.ed_sec_user = QLineEdit()
        self.ed_sec_user.setPlaceholderText("VD: pheduyet_xa_mau")
        self.ed_sec_pwd = QLineEdit()
        self.ed_sec_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_sec_pwd.setPlaceholderText("Mật khẩu Bí thư")
        btn_eye_sec = QPushButton("👁")
        btn_eye_sec.setCheckable(True)
        btn_eye_sec.setFixedWidth(36)
        btn_eye_sec.toggled.connect(
            lambda chk: self.ed_sec_pwd.setEchoMode(
                QLineEdit.EchoMode.Normal if chk else QLineEdit.EchoMode.Password
            )
        )
        form.addRow("TK && MK Bí thư:", _hbox(self.ed_sec_user, self.ed_sec_pwd, btn_eye_sec))

        # Unit (data-entry) credentials
        self.ed_unit_user = QLineEdit()
        self.ed_unit_user.setPlaceholderText("VD: kekhai_xa_mau_donvi")
        self.ed_unit_pwd = QLineEdit()
        self.ed_unit_pwd.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_unit_pwd.setPlaceholderText("Mật khẩu Nhập liệu")
        btn_eye_unit = QPushButton("👁")
        btn_eye_unit.setCheckable(True)
        btn_eye_unit.setFixedWidth(36)
        btn_eye_unit.toggled.connect(
            lambda chk: self.ed_unit_pwd.setEchoMode(
                QLineEdit.EchoMode.Normal if chk else QLineEdit.EchoMode.Password
            )
        )
        btn_same_pwd = QPushButton("= MK Bí thư")
        btn_same_pwd.setToolTip("Sao chép nhanh mật khẩu từ ô MK Bí thư sang MK Nhập liệu")
        btn_same_pwd.clicked.connect(lambda: self.ed_unit_pwd.setText(self.ed_sec_pwd.text()))
        form.addRow("TK && MK Nhập liệu:", _hbox(self.ed_unit_user, self.ed_unit_pwd, btn_eye_unit, btn_same_pwd))

        # Excel file picker (optional -> leave blank to auto-scan)
        self.ed_excel_file = QLineEdit()
        self.ed_excel_file.setPlaceholderText("Để trống = tự quét file 10 biểu khớp Mã hồ sơ trong thư mục kê khai / DU_LIEU")
        btn_pick_xlsx = QPushButton("Chọn tệp...")
        btn_pick_xlsx.clicked.connect(self._on_pick_excel)
        btn_clear_xlsx = QPushButton("Xóa")
        btn_clear_xlsx.setFixedWidth(48)
        btn_clear_xlsx.clicked.connect(lambda: self.ed_excel_file.clear())
        form.addRow("File Excel kê khai (.xlsx):", _hbox(self.ed_excel_file, btn_pick_xlsx, btn_clear_xlsx))

        root.addLayout(form)

        # Optional reverse-sync back into Account Excel
        self.chk_sync_excel = QCheckBox(
            f"Đồng bộ ngược TK/MK mới vào file Excel tài khoản ({Path(self._account_excel_path).name})"
            if self._account_excel_path
            else "Đồng bộ ngược TK/MK vào file Excel tài khoản"
        )
        has_acct_xlsx = bool(self._account_excel_path and Path(self._account_excel_path).exists())
        self.chk_sync_excel.setVisible(has_acct_xlsx)
        self.chk_sync_excel.setChecked(has_acct_xlsx)
        root.addWidget(self.chk_sync_excel)

        if prefill_unit is not None:
            self.ed_unit_code.setText(prefill_unit.unit_code)
            self.ed_sec_user.setText(prefill_unit.secretary_creds.username)
            self.ed_sec_pwd.setText(prefill_unit.secretary_creds.password)
            self.ed_unit_user.setText(prefill_unit.unit_creds.username)
            self.ed_unit_pwd.setText(prefill_unit.unit_creds.password)
            if self.ed_upper_sec is not None and prefill_unit.upper_secretary_creds is not None:
                self.ed_upper_sec.setText(
                    f"{prefill_unit.upper_secretary_creds.username} | {prefill_unit.upper_secretary_creds.password}"
                )

        root.addStretch()

        foot = QHBoxLayout()
        foot.addStretch()
        btn_cancel = QPushButton("Hủy")
        btn_cancel.clicked.connect(self.reject)
        self.btn_submit = QPushButton("+ Kiểm tra && Thêm vào hàng đợi")
        self.btn_submit.setObjectName("primaryBtn")
        self.btn_submit.clicked.connect(self._on_submit)
        foot.addWidget(btn_cancel)
        foot.addWidget(self.btn_submit)
        root.addLayout(foot)

    def _on_pick_excel(self) -> None:
        start_dir = ""
        for d in self._auto_search_dirs:
            if d and Path(d).exists():
                start_dir = str(d)
                break
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Chọn file Excel kê khai 10 biểu (.xlsx)",
            start_dir or str(get_app_base_dir()),
            "Excel Workbook (*.xlsx)",
        )
        if chosen:
            self.ed_excel_file.setText(chosen)
            if not self.ed_unit_code.text().strip():
                auto_code = extract_doc_code_from_excel_filename(chosen)
                if auto_code:
                    self.ed_unit_code.setText(auto_code)

    def _on_submit(self) -> None:
        try:
            unit, synced = create_or_update_manual_unit(
                unit_code=self.ed_unit_code.text().strip(),
                secretary_user=self.ed_sec_user.text().strip(),
                secretary_pwd=self.ed_sec_pwd.text().strip(),
                unit_user=self.ed_unit_user.text().strip(),
                unit_pwd=self.ed_unit_pwd.text().strip(),
                target_root_dir=self._target_root_dir,
                hierarchy_levels=self._hierarchy_levels,
                upper_secretary_line=self.ed_upper_sec.text().strip() if self.ed_upper_sec else "",
                excel_file_path=self.ed_excel_file.text().strip(),
                auto_search_dirs=self._auto_search_dirs,
                expected_period=self._expected_period,
                sync_account_excel_path=(
                    self._account_excel_path if self.chk_sync_excel.isVisible() and self.chk_sync_excel.isChecked() else ""
                ),
            )
        except Exception as exc:
            QMessageBox.warning(self, "Chưa thể thêm đơn vị", str(exc))
            return

        self.result_unit = unit
        self.synced_excel_rows = synced
        self.accept()
