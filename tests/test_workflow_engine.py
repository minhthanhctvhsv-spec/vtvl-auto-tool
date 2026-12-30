"""End-to-end mocked workflow tests covering 10 steps, fail-fast, resume, retries, and independent packaging."""
from pathlib import Path
from typing import Dict, List

from src.constants import PackagingGroup, UnitStatus, WorkflowStep
from src.logger_setup import setup_logger
from src.models import AutomationError, NetworkError, RunConfig, SessionExpiredError, UnitInput
from src.queue_manager import QueueManager
from src.report_exporter import ReportManager
from src.state_manager import StateManager
from src.workflow_engine import WorkflowEngine
from tests.test_validator import create_unit_folder


class FakeWebDriver:
    def __init__(self):
        self.calls: List[str] = []
        self.fail_step2_once_network = False
        self.already_returned_codes = set()
        self.group_ready_codes = set()

    def ensure_logged_in(self, creds, force_relogin=False, step: str = ""):
        self.calls.append(f"web_login:{creds.username}:{force_relogin}")

    def close(self) -> None:
        self.calls.append("web_close")

    def capture_screenshot(self, path: Path) -> str:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"PNG")
        return str(path)

    def step2a_upper_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
        upper_user = unit.upper_secretary_creds.username if unit.upper_secretary_creds else ""
        self.calls.append(f"step2a_upper:{upper_user}:{unit.unit_code}")
        if unit.unit_code in self.already_returned_codes:
            return {"already_returned": True, "profile_version": "V1", "status_return": "Đã trả từ trước (V1)"}
        return {"already_returned": False, "profile_version": "V1", "status_return": "Đã trả lại thành công (V1)"}

    def step2_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
        self.calls.append(f"step2:{unit.unit_code}")
        if self.fail_step2_once_network:
            self.fail_step2_once_network = False
            raise NetworkError("Simulated temporary network glitch")
        if unit.unit_code in self.already_returned_codes:
            return {"already_returned": True, "profile_version": "V1", "status_return": "Đã trả từ trước (V1)"}
        return {"already_returned": False, "profile_version": "V1", "status_return": "Đã trả lại thành công (V1)"}

    def step9_approve_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
        self.calls.append(f"step9:{unit.unit_code}")
        return {"profile_version": expected_version or "V2", "status_approve": "Đã phê duyệt"}

    def step10_check_and_package(self, unit: UnitInput) -> Dict:
        self.calls.append(f"step10:{unit.unit_code}")
        if unit.unit_code in self.group_ready_codes:
            return {
                "packaged": True,
                "commune_name": "Xã Quang Minh",
                "packaging_group": PackagingGroup.HDND_UBND.value,
                "status_package": "Đã đóng gói & gửi lên cấp trên (2/2)",
            }
        return {
            "packaged": False,
            "commune_name": "Xã Quang Minh",
            "packaging_group": PackagingGroup.HDND_UBND.value,
            "status_package": "Chưa đủ đơn vị nhóm HĐND + UBND xã (1/2) — không đóng gói.",
        }


class FakeDesktopDriver:
    def __init__(self):
        self.calls: List[str] = []
        self.fail_step6_code: str | None = None
        self.fail_step4_session_once = False
        self.sync_on_step3 = False

    def capture_screenshot(self, path: Path) -> str:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"PNG")
        return str(path)

    def step3_login_and_verify(self, unit: UnitInput, preserve_local_if_same_unit: bool = False) -> Dict:
        self.calls.append(f"step3:{unit.unit_code}:preserve={preserve_local_if_same_unit}")
        return {"desktop_user": unit.unit_creds.username, "synced_from_server": self.sync_on_step3}

    def step4_sync_from_server(self, unit: UnitInput) -> None:
        self.calls.append(f"step4:{unit.unit_code}")
        if self.fail_step4_session_once:
            self.fail_step4_session_once = False
            raise SessionExpiredError("Simulated lock/session timeout")

    def step5_delete_old_data(self, unit: UnitInput) -> Dict:
        self.calls.append(f"step5:{unit.unit_code}")
        return {"D2": 10, "A1": 5}

    def step6_import_excel(self, unit: UnitInput) -> Dict:
        self.calls.append(f"step6:{unit.unit_code}")
        if self.fail_step6_code == unit.unit_code:
            raise AutomationError(
                "Lỗi Excel sheet 3. B1_KhoiLuong dòng 5 cột D",
                step=WorkflowStep.STEP_6_DESKTOP_IMPORT.value,
                detail={"errors": [{"sheet": "3. B1_KhoiLuong", "row": "5", "column": "D", "message": "Thiếu số"}]},
            )
        return {"status_import": f"Đã kết chuyển ({unit.excel_meta.file_name})"}

    def step7_verify_data_and_readiness(self, unit: UnitInput) -> None:
        self.calls.append(f"step7:{unit.unit_code}")

    def step8_submit_profile(self, unit: UnitInput) -> Dict:
        self.calls.append(f"step8:{unit.unit_code}")
        return {"receipt_number": f"BN-{unit.unit_code[-4:]}", "profile_version": "V2", "status_submit": "Giao nộp thành công"}


def test_full_sequential_workflow_with_retries_and_independent_packaging(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")
    create_unit_folder(data_dir, "DON_VI_002", unit_code="CP-T01X09952.00.U002", excel_name="U002.xlsx")

    cfg = RunConfig(
        data_root_dir=str(data_dir),
        report_root_dir=str(rep_dir),
        period_label="Kỳ cập nhật kê khai 01/10/2025 – 30/09/2026",
        max_retries=3,
        retry_delay_sec=1,
    )
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    web = FakeWebDriver()
    web.fail_step2_once_network = True
    web.already_returned_codes.add("CP-T01X09952.00.U002")
    web.group_ready_codes.add("CP-T01X09952.00.U002")

    desk = FakeDesktopDriver()
    desk.fail_step4_session_once = True

    engine = WorkflowEngine(cfg, sm, rm, qm, logger, web_driver=web, desktop_driver=desk)
    ok = engine.run_all()
    assert ok is True

    st1 = sm.get("CP-T01X09952.00.U001")
    st2 = sm.get("CP-T01X09952.00.U002")
    assert st1.overall_status == UnitStatus.COMPLETED.value
    assert st2.overall_status == UnitStatus.COMPLETED.value
    assert "không đóng gói" in st1.status_package
    assert "Đã đóng gói" in st2.status_package
    assert "Đã trả từ trước" in st2.status_return
    assert st1.receipt_number == "BN-U001"
    assert rm.excel_file.exists()


def test_fail_fast_halt_and_resume_exact_step_without_rerunning_confirmed_steps(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")
    create_unit_folder(data_dir, "DON_VI_002", unit_code="CP-T01X09952.00.U002", excel_name="U002.xlsx")

    cfg = RunConfig(
        data_root_dir=str(data_dir),
        report_root_dir=str(rep_dir),
        retry_delay_sec=1,
        continue_on_unit_error=False,
    )
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    web = FakeWebDriver()
    desk = FakeDesktopDriver()
    desk.fail_step6_code = "CP-T01X09952.00.U001"

    engine = WorkflowEngine(cfg, sm, rm, qm, logger, web_driver=web, desktop_driver=desk)
    ok1 = engine.run_all()
    assert ok1 is False

    # Unit 1 halted at Step 6; Unit 2 was NEVER touched!
    st1 = sm.get("CP-T01X09952.00.U001")
    st2 = sm.get("CP-T01X09952.00.U002")
    assert st1.overall_status == UnitStatus.FAILED.value
    assert st1.current_step == WorkflowStep.STEP_6_DESKTOP_IMPORT.value
    assert st1.screenshot_path != ""
    assert st2.overall_status == UnitStatus.PENDING.value
    assert not any("U002" in c for c in web.calls + desk.calls)
    assert list(rm.errors_dir.glob("*.json"))

    # Simulate user fixing Excel and resuming tool
    web2 = FakeWebDriver()
    desk2 = FakeDesktopDriver()
    sm2 = StateManager(rm.state_file)
    qm2 = QueueManager(str(data_dir), cfg.period_label, sm2, stability_seconds=1)
    engine2 = WorkflowEngine(cfg, sm2, rm, qm2, logger, web_driver=web2, desktop_driver=desk2)
    ok2 = engine2.run_all()
    assert ok2 is True

    # Verify U001 did NOT re-run Steps 2, 4, 5 (only re-verified login Step 3 and resumed Step 6..10)
    assert "step2:CP-T01X09952.00.U001" not in web2.calls
    assert "step4:CP-T01X09952.00.U001" not in desk2.calls
    assert "step5:CP-T01X09952.00.U001" not in desk2.calls
    assert "step6:CP-T01X09952.00.U001" in desk2.calls
    assert "step9:CP-T01X09952.00.U001" in web2.calls
    assert sm2.get("CP-T01X09952.00.U001").overall_status == UnitStatus.COMPLETED.value
    assert sm2.get("CP-T01X09952.00.U002").overall_status == UnitStatus.COMPLETED.value


def test_continue_on_unit_error_retries_unit_3_times_then_moves_to_next_unit(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")
    create_unit_folder(data_dir, "DON_VI_002", unit_code="CP-T01X09952.00.U002", excel_name="U002.xlsx")

    # Default RunConfig has continue_on_unit_error=True and max_retries=3
    cfg = RunConfig(data_root_dir=str(data_dir), report_root_dir=str(rep_dir), retry_delay_sec=1)
    assert cfg.continue_on_unit_error is True
    assert cfg.max_retries == 3

    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    web = FakeWebDriver()
    desk = FakeDesktopDriver()
    desk.fail_step6_code = "CP-T01X09952.00.U001"

    engine = WorkflowEngine(cfg, sm, rm, qm, logger, web_driver=web, desktop_driver=desk)
    ok1 = engine.run_all()
    assert ok1 is False  # Finished queue with 1 unit failed

    # Unit 1 was retried EXACTLY 3 times at Step 6 before moving on to Unit 2!
    assert desk.calls.count("step6:CP-T01X09952.00.U001") == 3
    st1 = sm.get("CP-T01X09952.00.U001")
    st2 = sm.get("CP-T01X09952.00.U002")
    assert st1.overall_status == UnitStatus.FAILED.value
    assert st1.current_step == WorkflowStep.STEP_6_DESKTOP_IMPORT.value
    assert st2.overall_status == UnitStatus.COMPLETED.value
    assert "step6:CP-T01X09952.00.U002" in desk.calls
    assert "step10:CP-T01X09952.00.U002" in web.calls

    # Next run after user fixes Unit 1: skips completed Unit 2 and resumes Unit 1 from Step 6!
    web2 = FakeWebDriver()
    desk2 = FakeDesktopDriver()
    sm2 = StateManager(rm.state_file)
    qm2 = QueueManager(str(data_dir), cfg.period_label, sm2, stability_seconds=1)
    engine2 = WorkflowEngine(cfg, sm2, rm, qm2, logger, web_driver=web2, desktop_driver=desk2)
    ok2 = engine2.run_all()
    assert ok2 is True
    assert not any("U002" in c for c in web2.calls + desk2.calls)
    assert "step2:CP-T01X09952.00.U001" not in web2.calls
    assert "step6:CP-T01X09952.00.U001" in desk2.calls
    assert sm2.get("CP-T01X09952.00.U001").overall_status == UnitStatus.COMPLETED.value


def test_run_selected_units_only_and_exclude_removed_folders(tmp_path: Path):
    from src.validator import validate_all_folders

    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")
    create_unit_folder(data_dir, "DON_VI_002", unit_code="CP-T01X09952.00.U002", excel_name="U002.xlsx")

    units, issues = validate_all_folders(str(data_dir))
    assert not issues and len(units) == 2

    cfg = RunConfig(data_root_dir=str(data_dir), report_root_dir=str(rep_dir), retry_delay_sec=1)
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    web = FakeWebDriver()
    desk = FakeDesktopDriver()
    engine = WorkflowEngine(cfg, sm, rm, qm, logger, web_driver=web, desktop_driver=desk)

    # Run ONLY DON_VI_002 with auto_watch_new_folders=False -> DON_VI_001 MUST NOT be touched!
    ok = engine.run_all(prevalidated_units=[units[1]], auto_watch_new_folders=False)
    assert ok is True
    assert not any("U001" in c for c in web.calls + desk.calls)
    assert "step10:CP-T01X09952.00.U002" in web.calls
    assert sm.get("CP-T01X09952.00.U002").overall_status == UnitStatus.COMPLETED.value

    # Removing a unit from StateManager removes saved state cleanly
    assert sm.remove_unit("CP-T01X09952.00.U002") is True
    assert sm.get("CP-T01X09952.00.U002") is None

    # Excluding DON_VI_001 prevents auto_watch from re-adding it during a run of DON_VI_002
    web2 = FakeWebDriver()
    desk2 = FakeDesktopDriver()
    qm2 = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    engine2 = WorkflowEngine(cfg, sm, rm, qm2, logger, web_driver=web2, desktop_driver=desk2)
    ok2 = engine2.run_all(
        prevalidated_units=[units[1]],
        auto_watch_new_folders=True,
        excluded_folders={"DON_VI_001"},
    )
    assert ok2 is True
    assert not any("U001" in c for c in web2.calls + desk2.calls)


def test_manual_half_done_resume_and_server_sync_safety_guard(tmp_path: Path):
    from src.validator import validate_all_folders

    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    create_unit_folder(data_dir, "DON_VI_001", unit_code="CP-T01X09952.00.U001", excel_name="U001.xlsx")
    create_unit_folder(data_dir, "DON_VI_002", unit_code="CP-T01X09952.00.U002", excel_name="U002.xlsx")
    units, issues = validate_all_folders(str(data_dir))
    assert not issues

    cfg = RunConfig(data_root_dir=str(data_dir), report_root_dir=str(rep_dir), retry_delay_sec=1)
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    logger = setup_logger(rm.log_file)

    # Case 1: User already did Steps 1-8 manually by hand -> jump straight to STEP_9_WEB_APPROVE!
    sm.ensure_unit(units[0])
    sm.set_start_step("CP-T01X09952.00.U001", WorkflowStep.STEP_9_WEB_APPROVE)
    web1 = FakeWebDriver()
    desk1 = FakeDesktopDriver()
    qm1 = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    eng1 = WorkflowEngine(cfg, sm, rm, qm1, logger, web_driver=web1, desktop_driver=desk1)
    assert eng1.run_all(prevalidated_units=[units[0]], auto_watch_new_folders=False) is True
    assert desk1.calls == []  # Never touched Desktop App!
    assert [c for c in web1.calls if c != "web_close"] == ["step9:CP-T01X09952.00.U001", "step10:CP-T01X09952.00.U001"]
    assert sm.get("CP-T01X09952.00.U001").overall_status == UnitStatus.COMPLETED.value

    # Case 2: Resuming at STEP_7 when Desktop App had to login fresh & sync from server (synced_from_server=True)
    # MUST automatically re-run STEP_5 (delete pulled server data) AND STEP_6 (re-import Excel) before STEP_7/8!
    sm.ensure_unit(units[1])
    sm.set_start_step("CP-T01X09952.00.U002", WorkflowStep.STEP_7_DESKTOP_VERIFY)
    web2 = FakeWebDriver()
    desk2 = FakeDesktopDriver()
    desk2.sync_on_step3 = True
    qm2 = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    eng2 = WorkflowEngine(cfg, sm, rm, qm2, logger, web_driver=web2, desktop_driver=desk2)
    assert eng2.run_all(prevalidated_units=[units[1]], auto_watch_new_folders=False) is True
    assert "step3:CP-T01X09952.00.U002:preserve=True" in desk2.calls
    assert "step5:CP-T01X09952.00.U002" in desk2.calls
    assert "step6:CP-T01X09952.00.U002" in desk2.calls
    assert "step7:CP-T01X09952.00.U002" in desk2.calls
    assert "step8:CP-T01X09952.00.U002" in desk2.calls
    assert sm.get("CP-T01X09952.00.U002").overall_status == UnitStatus.COMPLETED.value


def test_three_tier_workflow_upper_return_then_shortened_lower_approve_package(tmp_path: Path):
    import openpyxl

    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    create_unit_folder(
        data_dir,
        "DON_VI_001",
        unit_code="CP-T01X09952.00.U001",
        excel_name="U001.xlsx",
        bi_thu_cap_tren="bt_tinh | MatKhauTinh123",
        bi_thu="bt_xa | MatKhauXa123",
        nhap_lieu="dv_u1 | dv_p1",
    )
    create_unit_folder(
        data_dir,
        "DON_VI_002",
        unit_code="CP-T01X09952.00.U002",
        excel_name="U002.xlsx",
        bi_thu_cap_tren="bt_tinh | MatKhauTinh123",
        bi_thu="bt_xa | MatKhauXa123",
        nhap_lieu="dv_u2 | dv_p2",
    )

    cfg = RunConfig(
        data_root_dir=str(data_dir),
        report_root_dir=str(rep_dir),
        retry_delay_sec=1,
        hierarchy_levels=3,
    )
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1, hierarchy_levels=3)
    logger = setup_logger(rm.log_file)

    web = FakeWebDriver()
    web.group_ready_codes.add("CP-T01X09952.00.U002")
    desk = FakeDesktopDriver()
    engine = WorkflowEngine(cfg, sm, rm, qm, logger, web_driver=web, desktop_driver=desk)

    assert engine.run_all() is True

    # Verify exact shortened 3-tier order for U001:
    # Step 2A (upper) -> web_close (session isolation!) -> Step 2B (lower) -> Steps 3..8 -> Step 9 (lower) -> Step 10 (lower)
    # and NEVER calls upper secretary again at the end!
    u1_2a_idx = web.calls.index("step2a_upper:bt_tinh:CP-T01X09952.00.U001")
    u1_2b_idx = web.calls.index("step2:CP-T01X09952.00.U001")
    u1_9_idx = web.calls.index("step9:CP-T01X09952.00.U001")
    u1_10_idx = web.calls.index("step10:CP-T01X09952.00.U001")
    assert u1_2a_idx < u1_2b_idx < u1_9_idx < u1_10_idx
    assert "web_close" in web.calls[u1_2a_idx + 1 : u1_2b_idx]
    assert web.calls.count("step2a_upper:bt_tinh:CP-T01X09952.00.U001") == 1

    st1 = sm.get("CP-T01X09952.00.U001")
    st2 = sm.get("CP-T01X09952.00.U002")
    assert st1.overall_status == UnitStatus.COMPLETED.value
    assert st1.upper_secretary_user == "bt_tinh"
    assert st1.secretary_user == "bt_xa"
    assert "Đã trả lại thành công" in st1.status_upper_return
    assert "Đã trả lại thành công" in st1.status_return
    assert "Đã phê duyệt" in st1.status_approve
    assert st2.overall_status == UnitStatus.COMPLETED.value
    assert "Đã đóng gói" in st2.status_package

    # Verify ket_qua.xlsx displays both Upper & Lower secretary info cleanly
    wb = openpyxl.load_workbook(rm.excel_file, data_only=True)
    ws = wb.active
    row2_vals = [ws.cell(row=2, column=c).value for c in range(1, 16)]
    wb.close()
    assert any("Cấp trên: bt_tinh" in str(v or "") and "Cấp dưới: bt_xa" in str(v or "") for v in row2_vals)
    assert any("Cấp trên:" in str(v or "") and "Cấp dưới:" in str(v or "") for v in row2_vals)

    # Verify resuming a 3-tier unit whose STEP_2_WEB_RETURN is already done skips STEP_2A_WEB_UPPER_RETURN!
    sm.set_start_step("CP-T01X09952.00.U001", WorkflowStep.STEP_6_DESKTOP_IMPORT)
    assert sm.next_step_for("CP-T01X09952.00.U001", hierarchy_levels=3) == WorkflowStep.STEP_6_DESKTOP_IMPORT
    # And in 2-tier mode, STEP_2A_WEB_UPPER_RETURN is ALWAYS skipped!
    sm.reset_unit("CP-T01X09952.00.U001")
    assert sm.next_step_for("CP-T01X09952.00.U001", hierarchy_levels=2) == WorkflowStep.STEP_1_VALIDATE
    sm.mark_step_completed("CP-T01X09952.00.U001", WorkflowStep.STEP_1_VALIDATE)
    assert sm.next_step_for("CP-T01X09952.00.U001", hierarchy_levels=2) == WorkflowStep.STEP_2_WEB_RETURN
    assert sm.next_step_for("CP-T01X09952.00.U001", hierarchy_levels=3) == WorkflowStep.STEP_2A_WEB_UPPER_RETURN
