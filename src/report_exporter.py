"""Report exporter creating BAO_CAO/ket_qua.xlsx, BAO_CAO/loi/, and screenshots layout."""
import json
import os
import threading
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from .constants import STEP_DISPLAY_NAMES, UnitStatus, WorkflowStep
from .models import UnitState

REPORT_COLUMNS = [
    ("STT", 6),
    ("Mã đơn vị", 24),
    ("Tên đơn vị", 32),
    ("Tên thư mục", 22),
    ("Tên file Excel", 36),
    ("Tài khoản Bí thư", 20),
    ("Tài khoản nhập liệu", 20),
    ("Thời gian bắt đầu", 20),
    ("Thời gian kết thúc", 20),
    ("Bước hiện tại", 34),
    ("Trạng thái chung", 16),
    ("Số biên nhận", 24),
    ("Trạng thái trả hồ sơ", 26),
    ("Trạng thái nhập dữ liệu", 24),
    ("Trạng thái giao nộp", 24),
    ("Trạng thái phê duyệt", 24),
    ("Trạng thái đóng gói", 30),
    ("Nội dung lỗi", 48),
    ("Ảnh chụp lỗi", 40),
]

STATUS_VN = {
    UnitStatus.PENDING.value: "Chờ xử lý",
    UnitStatus.IN_PROGRESS.value: "Đang xử lý",
    UnitStatus.COMPLETED.value: "Hoàn thành",
    UnitStatus.FAILED.value: "Lỗi (đã dừng)",
    UnitStatus.STOPPED.value: "Dừng khẩn cấp",
}


class ReportManager:
    def __init__(self, report_root_dir: str):
        self.root = Path(report_root_dir)
        self.screenshots_dir = self.root / "anh_chup_man_hinh"
        self.errors_dir = self.root / "loi"
        self.state_file = self.root / "trang_thai.json"
        self.log_file = self.root / "nhat_ky_chay.log"
        self.excel_file = self.root / "ket_qua.xlsx"
        self._lock = threading.RLock()
        self.ensure_directories()

    def ensure_directories(self) -> None:
        self.root.mkdir(parents=True, exist_ok=True)
        self.screenshots_dir.mkdir(parents=True, exist_ok=True)
        self.errors_dir.mkdir(parents=True, exist_ok=True)

    def make_screenshot_path(self, unit_code: str, tag: str) -> Path:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_code = "".join(c if c.isalnum() or c in "-_." else "_" for c in (unit_code or "SYSTEM"))
        safe_tag = "".join(c if c.isalnum() or c in "-_" else "_" for c in tag)
        return self.screenshots_dir / f"{safe_code}_{safe_tag}_{ts}.png"

    def save_error_detail(
        self,
        unit_code: str,
        step: str,
        error_message: str,
        detail: Optional[Dict[str, Any]] = None,
        screenshot_path: str = "",
    ) -> Path:
        with self._lock:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_code = "".join(c if c.isalnum() or c in "-_." else "_" for c in (unit_code or "SYSTEM"))
            err_json = self.errors_dir / f"{safe_code}_{ts}.json"
            err_txt = self.errors_dir / f"{safe_code}_{ts}.txt"

            payload = {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "unit_code": unit_code,
                "step": step,
                "error_message": error_message,
                "screenshot_path": screenshot_path,
                "detail": detail or {},
            }
            with open(err_json, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)

            lines = [
                f"Thời điểm: {payload['timestamp']}",
                f"Mã đơn vị: {unit_code}",
                f"Bước lỗi : {step}",
                f"Nội dung : {error_message}",
                f"Ảnh chụp : {screenshot_path or '(không có)'}",
                "",
            ]
            if detail:
                lines.append("Chi tiết:")
                lines.append(json.dumps(detail, ensure_ascii=False, indent=2))

            with open(err_txt, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))

            return err_json

    def export_excel(self, states: List[UnitState]) -> Path:
        with self._lock:
            return self._export_excel_locked(states)

    def _export_excel_locked(self, states: List[UnitState]) -> Path:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ket_Qua_Xu_Ly"

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", name="Segoe UI", size=10)
        body_font = Font(name="Segoe UI", size=10)

        fill_ok = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        fill_err = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        fill_run = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        for col_idx, (title, width) in enumerate(REPORT_COLUMNS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=title)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = width

        ws.freeze_panes = "A2"

        for row_idx, st in enumerate(states, start=2):
            step_label = st.current_step
            try:
                step_label = STEP_DISPLAY_NAMES.get(WorkflowStep(st.current_step), st.current_step)
            except Exception:
                pass

            sec_display = (
                f"Cấp trên: {st.upper_secretary_user} | Cấp dưới: {st.secretary_user}"
                if st.upper_secretary_user
                else st.secretary_user
            )
            ret_display = (
                f"Cấp trên: {st.status_upper_return} | Cấp dưới: {st.status_return}"
                if st.status_upper_return
                else st.status_return
            )

            values = [
                row_idx - 1,
                st.unit_code,
                st.unit_name,
                st.folder_name,
                st.excel_file,
                sec_display,
                st.unit_user,
                st.start_time,
                st.end_time,
                step_label,
                STATUS_VN.get(st.overall_status, st.overall_status),
                st.receipt_number,
                ret_display,
                st.status_import,
                st.status_submit,
                st.status_approve,
                st.status_package,
                st.error_message,
                st.screenshot_path,
            ]
            row_fill = None
            if st.overall_status == UnitStatus.COMPLETED.value:
                row_fill = fill_ok
            elif st.overall_status == UnitStatus.FAILED.value:
                row_fill = fill_err
            elif st.overall_status == UnitStatus.IN_PROGRESS.value:
                row_fill = fill_run

            for col_idx, val in enumerate(values, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = body_font
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                if row_fill is not None:
                    cell.fill = row_fill

        tmp_file = self.excel_file.with_suffix(".tmp.xlsx")
        try:
            wb.save(tmp_file)
        finally:
            wb.close()
        try:
            os.replace(tmp_file, self.excel_file)
            return self.excel_file
        except PermissionError:
            # If user currently has ket_qua.xlsx open in Microsoft Excel, keep backup copy
            fallback = self.root / f"ket_qua_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            os.replace(tmp_file, fallback)
            return fallback
