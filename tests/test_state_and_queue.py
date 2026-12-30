"""Tests for StateManager, QueueManager (Mode-A dynamic folder watcher), and ReportManager."""
import time
from pathlib import Path
import openpyxl

from src.constants import UnitStatus, WorkflowStep
from src.queue_manager import QueueManager
from src.report_exporter import ReportManager
from src.state_manager import StateManager
from src.validator import validate_all_folders
from tests.test_validator import create_unit_folder


def test_state_persistence_and_resume_next_step(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    report_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")

    units, issues = validate_all_folders(str(data_dir))
    assert not issues

    rm = ReportManager(str(report_dir))
    sm = StateManager(rm.state_file)
    sm.ensure_unit(units[0])
    sm.mark_step_completed("CP-T01X09952.00.U001", WorkflowStep.STEP_1_VALIDATE)
    sm.mark_step_completed("CP-T01X09952.00.U001", WorkflowStep.STEP_2_WEB_RETURN, status_return="OK")
    sm.mark_unit_failed("CP-T01X09952.00.U001", WorkflowStep.STEP_3_DESKTOP_LOGIN.value, "Test fail")

    # Reload from disk to simulate app restart
    sm2 = StateManager(rm.state_file)
    assert sm2.next_step_for("CP-T01X09952.00.U001") == WorkflowStep.STEP_3_DESKTOP_LOGIN
    assert not sm2.is_completed("CP-T01X09952.00.U001")

    # Export Excel report and check columns
    out_xlsx = rm.export_excel(sm2.all_states())
    assert out_xlsx.exists()
    wb = openpyxl.load_workbook(out_xlsx)
    ws = wb.active
    assert ws.max_row == 2
    assert ws["B2"].value == "CP-T01X09952.00.U001"
    assert "Test fail" in ws["R2"].value
    wb.close()


def test_queue_dynamic_discovery_mode_a_and_skip_completed(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    report_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")
    create_unit_folder(data_dir, "DON_VI_002", unit_code="CP-T01X09952.00.U002", excel_name="U002.xlsx")

    units, issues = validate_all_folders(str(data_dir))
    assert not issues

    rm = ReportManager(str(report_dir))
    sm = StateManager(rm.state_file)
    sm.ensure_unit(units[0])
    sm.mark_unit_completed("CP-T01X09952.00.U001")

    qm = QueueManager(str(data_dir), "", sm, stability_seconds=1)
    enq, skipped = qm.seed_units(units)
    assert enq == 1
    assert skipped == 1

    # Add new folder while running -> first scan sees it as pending stability
    create_unit_folder(data_dir, "DON_VI_003", unit_code="CP-T01X09952.00.U003", excel_name="U003.xlsx")
    added1, iss1 = qm.scan_for_new_folders(force_immediate=False)
    assert not added1 and not iss1
    assert "DON_VI_003" in qm.pending_stability_names()

    # Wait for stability window -> appended to tail of FIFO queue
    time.sleep(1.15)
    added2, iss2 = qm.scan_for_new_folders(force_immediate=False)
    assert not iss2
    assert len(added2) == 1
    assert added2[0].unit_code == "CP-T01X09952.00.U003"

    first = qm.pop_next()
    second = qm.pop_next()
    assert first.unit_code == "CP-T01X09952.00.U002"
    assert second.unit_code == "CP-T01X09952.00.U003"
