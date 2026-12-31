"""Atomic persistent state store for BAO_CAO/trang_thai.json and resume logic."""
import json
import os
import threading
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

from .constants import ORDERED_STEPS, UnitStatus, WorkflowStep
from .models import UnitInput, UnitState


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class StateManager:
    def __init__(self, state_file: Path):
        self.state_file = state_file
        self.state_file.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._states: Dict[str, UnitState] = {}
        self.load()

    def load(self) -> None:
        with self._lock:
            if not self.state_file.exists():
                self._states = {}
                return
            try:
                with open(self.state_file, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                units_raw = raw.get("units", {}) if isinstance(raw, dict) else {}
                self._states = {
                    code: UnitState.from_dict(item)
                    for code, item in units_raw.items()
                }
            except Exception as exc:
                raise RuntimeError(
                    f"Tệp trạng thái {self.state_file} bị hỏng hoặc không đọc được: {exc}"
                ) from exc

    def save(self) -> None:
        with self._lock:
            payload = {
                "updated_at": now_str(),
                "total_units": len(self._states),
                "units": {code: st.to_dict() for code, st in self._states.items()},
            }
            tmp_path = self.state_file.with_suffix(".json.tmp")
            with open(tmp_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            os.replace(tmp_path, self.state_file)

    def get(self, unit_code: str) -> Optional[UnitState]:
        with self._lock:
            return self._states.get(unit_code)

    def all_states(self) -> List[UnitState]:
        with self._lock:
            return list(self._states.values())

    def remove_unit(self, unit_code: str) -> bool:
        """Remove a unit's saved state from trang_thai.json (does NOT touch files in DU_LIEU)."""
        with self._lock:
            if unit_code in self._states:
                del self._states[unit_code]
                self.save()
                return True
            return False

    def reset_unit(self, unit_code: str) -> bool:
        """Reset a unit's progress back to PENDING (Step 1) so the user can explicitly re-run it."""
        with self._lock:
            st = self._states.get(unit_code)
            if st is None:
                return False
            st.overall_status = UnitStatus.PENDING.value
            st.current_step = ""
            st.completed_steps = []
            st.start_time = ""
            st.end_time = ""
            st.receipt_number = ""
            st.status_upper_return = ""
            st.status_return = "Chưa xử lý"
            st.status_import = "Chưa xử lý"
            st.status_submit = "Chưa xử lý"
            st.status_approve = "Chưa xử lý"
            st.status_package = "Chưa xử lý"
            st.error_message = ""
            st.error_detail = None
            st.screenshot_path = ""
            st.updated_at = now_str()
            self.save()
            return True

    def set_start_step(self, unit_code: str, start_step: WorkflowStep) -> bool:
        """Configure a unit to start/resume explicitly from `start_step` (e.g. after manual work).
        Marks steps prior to `start_step` as completed and clears `start_step` onward.
        """
        with self._lock:
            st = self._states.get(unit_code)
            if st is None:
                return False
            idx = ORDERED_STEPS.index(start_step)
            st.completed_steps = [s.value for s in ORDERED_STEPS[:idx]]
            st.overall_status = UnitStatus.PENDING.value
            st.current_step = start_step.value
            st.end_time = ""
            st.error_message = ""
            st.error_detail = None
            st.screenshot_path = ""
            if idx == 0:
                st.start_time = ""
                st.receipt_number = ""
                st.profile_version = ""
                st.status_upper_return = ""
                st.status_return = "Chưa xử lý"
                st.status_import = "Chưa xử lý"
                st.status_submit = "Chưa xử lý"
                st.status_approve = "Chưa xử lý"
                st.status_package = "Chưa xử lý"
            st.updated_at = now_str()
            self.save()
            return True

    def ensure_unit(self, unit: UnitInput) -> UnitState:
        with self._lock:
            sec_user = unit.secretary_creds.username if unit.secretary_creds else ""
            upper_sec_user = unit.upper_secretary_creds.username if unit.upper_secretary_creds else ""
            existing = self._states.get(unit.unit_code)
            if existing is None:
                st = UnitState(
                    unit_code=unit.unit_code,
                    folder_name=unit.folder_name,
                    folder_path=unit.folder_path,
                    unit_name=unit.excel_meta.unit_name,
                    excel_file=unit.excel_meta.file_name,
                    excel_period=unit.excel_meta.period_text,
                    secretary_user=sec_user,
                    upper_secretary_user=upper_sec_user,
                    unit_user=unit.unit_creds.username,
                    overall_status=UnitStatus.PENDING.value,
                    updated_at=now_str(),
                )
                self._states[unit.unit_code] = st
                self.save()
                return st
            # Refresh metadata paths without wiping confirmed progress
            existing.folder_name = unit.folder_name
            existing.folder_path = unit.folder_path
            existing.unit_name = unit.excel_meta.unit_name
            existing.excel_file = unit.excel_meta.file_name
            existing.excel_period = unit.excel_meta.period_text
            existing.secretary_user = sec_user
            existing.upper_secretary_user = upper_sec_user
            existing.unit_user = unit.unit_creds.username
            existing.updated_at = now_str()
            self.save()
            return existing

    def is_completed(self, unit_code: str) -> bool:
        with self._lock:
            st = self._states.get(unit_code)
            return st is not None and st.overall_status == UnitStatus.COMPLETED.value

    def next_step_for(self, unit_code: str, hierarchy_levels: int = 2) -> Optional[WorkflowStep]:
        """Return the first unconfirmed step in ORDERED_STEPS, or None if all confirmed.

        Automatically skips STEP_2A_WEB_UPPER_RETURN when running in 2-tier mode OR when
        STEP_2_WEB_RETURN (lower secretary return) is already confirmed complete!
        """
        with self._lock:
            st = self._states.get(unit_code)
            if st is None:
                return ORDERED_STEPS[0]
            done = set(st.completed_steps)
            for step in ORDERED_STEPS:
                if step == WorkflowStep.STEP_2A_WEB_UPPER_RETURN:
                    if hierarchy_levels < 3 or WorkflowStep.STEP_2_WEB_RETURN.value in done:
                        continue
                if step.value not in done:
                    return step
            return None

    def mark_step_started(self, unit_code: str, step: WorkflowStep) -> UnitState:
        with self._lock:
            st = self._states[unit_code]
            if not st.start_time:
                st.start_time = now_str()
            st.overall_status = UnitStatus.IN_PROGRESS.value
            st.current_step = step.value
            st.error_message = ""
            st.error_detail = None
            st.updated_at = now_str()
            self.save()
            return st

    def mark_step_completed(
        self,
        unit_code: str,
        step: WorkflowStep,
        **updates,
    ) -> UnitState:
        with self._lock:
            st = self._states[unit_code]
            if step.value not in st.completed_steps:
                st.completed_steps.append(step.value)
            for k, v in updates.items():
                if hasattr(st, k):
                    setattr(st, k, v)
            st.updated_at = now_str()
            self.save()
            return st

    def invalidate_steps(self, unit_code: str, step_values: set) -> List[str]:
        """Thread-safely remove steps from completed_steps and persist immediately."""
        with self._lock:
            st = self._states[unit_code]
            removed = [s for s in st.completed_steps if s in step_values]
            if removed:
                st.completed_steps = [s for s in st.completed_steps if s not in step_values]
                st.updated_at = now_str()
                self.save()
            return removed

    def mark_unit_completed(self, unit_code: str, **updates) -> UnitState:
        with self._lock:
            st = self._states[unit_code]
            for k, v in updates.items():
                if hasattr(st, k):
                    setattr(st, k, v)
            st.overall_status = UnitStatus.COMPLETED.value
            st.end_time = now_str()
            st.error_message = ""
            st.error_detail = None
            st.screenshot_path = ""
            st.updated_at = now_str()
            self.save()
            return st

    def mark_unit_failed(
        self,
        unit_code: str,
        step: str,
        error_message: str,
        error_detail: Optional[dict] = None,
        screenshot_path: str = "",
    ) -> UnitState:
        with self._lock:
            st = self._states[unit_code]
            st.overall_status = UnitStatus.FAILED.value
            if step:
                st.current_step = step
            st.error_message = error_message
            st.error_detail = error_detail
            if screenshot_path:
                st.screenshot_path = screenshot_path
            st.end_time = now_str()
            st.updated_at = now_str()
            self.save()
            return st

    def mark_unit_stopped(self, unit_code: str, reason: str = "Người dùng dừng khẩn cấp") -> UnitState:
        with self._lock:
            st = self._states[unit_code]
            st.overall_status = UnitStatus.STOPPED.value
            st.error_message = reason
            st.updated_at = now_str()
            self.save()
            return st
