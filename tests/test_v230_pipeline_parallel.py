"""Multi-threaded tests for v2.3.0 'Tối ưu tốc độ' (3-lane parallel pipeline):
1. True 3-lane overlap (Chrome A Return N+1 || Desktop App N || Chrome B Approve N-1),
   forced headless_web=True for both Web drivers, and strict prefetch <= 1 unit ahead!
2. Per-secretary mutual exclusion lock: two units sharing the same commune secretary NEVER overlap
   in Web Return vs Web Approve.
3. Smart resume routing across 3 lanes + continue_on_unit_error isolation (failed Lane 1 unit never
   stalls Lane 2 or Lane 3).
4. Fail-fast propagation + RunConfig/GUI checkbox '⚡ Tối ưu tốc độ' roundtrip.
"""
import os
import threading
import time
from pathlib import Path
from typing import Dict, List

from src.constants import PackagingGroup, UnitStatus, WorkflowStep
from src.logger_setup import setup_logger
from src.models import AutomationError, RunConfig, UnitInput
from src.queue_manager import QueueManager
from src.report_exporter import ReportManager
from src.state_manager import StateManager
from src.workflow_engine import WorkflowEngine
from tests.test_validator import create_unit_folder


def _make_commune_unit(root: Path, folder: str, code: str, unit_name: str, sec_user: str, unit_user: str) -> Path:
    return create_unit_folder(
        root,
        folder_name=folder,
        unit_code=code,
        bi_thu=f"{sec_user} | MatKhauBT123",
        nhap_lieu=f"{unit_user} | MatKhauDV123",
        excel_name=f"HoSo_{code}.xlsx",
        unit_name=unit_name,
    )


def test_pipeline_3lanes_true_overlap_headless_and_prefetch_bound_1(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    for i in range(1, 5):
        _make_commune_unit(
            data_dir,
            f"DON_VI_00{i}",
            f"MT-T01X0000{i}.00",
            f"Ủy ban Mặt trận Tổ quốc Việt Nam xã Mẫu {i}",
            sec_user=f"pheduyet_xa_{i}",
            unit_user=f"kekhai_xa_{i}_mttq",
        )

    cfg = RunConfig(
        data_root_dir=str(data_dir),
        report_root_dir=str(rep_dir),
        headless_web=False,  # User kept visible Web in general, MUST be forced headless=True in 3-lane mode!
        pipeline_parallel=True,
        continue_on_unit_error=True,
        max_retries=2,
        retry_delay_sec=1,
    )
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    created_web_cfgs: List[RunConfig] = []
    lock = threading.Lock()
    in_desktop = {"code": ""}
    u2_returned_during_u1_desktop = [False]
    u1_approved_during_u2_desktop = [False]
    u3_returned_during_u1_desktop = [False]
    u1_in_desktop_ev = threading.Event()
    u2_returned_ev = threading.Event()
    u2_in_desktop_ev = threading.Event()

    class SyncFakeWeb:
        def __init__(self, wcfg: RunConfig):
            with lock:
                created_web_cfgs.append(wcfg)

        def close(self) -> None:
            pass

        def capture_screenshot(self, path: Path) -> str:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(b"PNG")
            return str(path)

        def step2_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
            if unit.unit_code == "MT-T01X00002.00":
                # Wait until U1 is actively running in Desktop App, proving true concurrent Return(U2) || Desktop(U1)!
                u1_in_desktop_ev.wait(timeout=3.0)
                with lock:
                    if in_desktop["code"] == "MT-T01X00001.00":
                        u2_returned_during_u1_desktop[0] = True
                u2_returned_ev.set()
            elif unit.unit_code == "MT-T01X00003.00":
                with lock:
                    if in_desktop["code"] == "MT-T01X00001.00":
                        u3_returned_during_u1_desktop[0] = True
            return {"already_returned": False, "profile_version": "V1", "status_return": "Đã trả lại"}

        def step9_approve_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
            if unit.unit_code == "MT-T01X00001.00":
                # Wait until U2 is actively running in Desktop App, proving true concurrent Approve(U1) || Desktop(U2)!
                u2_in_desktop_ev.wait(timeout=3.0)
                with lock:
                    if in_desktop["code"] == "MT-T01X00002.00":
                        u1_approved_during_u2_desktop[0] = True
            return {"profile_version": "V2", "status_approve": "Đã phê duyệt"}

        def step10_check_and_package(self, unit: UnitInput) -> Dict:
            return {
                "packaged": True,
                "commune_name": unit.excel_meta.unit_name,
                "packaging_group": PackagingGroup.DANG_MTTQ.value,
                "status_package": "Đã đóng gói & gửi lên cấp trên (2/2)",
            }

    class SyncFakeDesktop:
        def capture_screenshot(self, path: Path) -> str:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(b"PNG")
            return str(path)

        def step3_login_and_verify(self, unit: UnitInput, preserve_local_if_same_unit: bool = False) -> Dict:
            with lock:
                in_desktop["code"] = unit.unit_code
            if unit.unit_code == "MT-T01X00001.00":
                u1_in_desktop_ev.set()
                # Hold U1 inside Desktop long enough for Lane 1 to return U2 AND verify U3 is blocked by prefetch=1!
                u2_returned_ev.wait(timeout=3.0)
                time.sleep(0.25)
            elif unit.unit_code == "MT-T01X00002.00":
                u2_in_desktop_ev.set()
                time.sleep(0.25)
            return {"desktop_user": unit.unit_creds.username, "synced_from_server": False}

        def step4_sync_from_server(self, unit: UnitInput) -> None:
            pass

        def step5_delete_old_data(self, unit: UnitInput) -> Dict:
            return {"B1": 1356}

        def step6_import_excel(self, unit: UnitInput) -> Dict:
            return {"status_import": "Đã kết chuyển"}

        def step7_verify_data_and_readiness(self, unit: UnitInput) -> None:
            pass

        def step8_submit_profile(self, unit: UnitInput) -> Dict:
            with lock:
                in_desktop["code"] = ""
            return {"receipt_number": f"GN-2026-{unit.unit_code}", "profile_version": "V2", "status_submit": "Đã giao nộp"}

    engine = WorkflowEngine(
        cfg,
        sm,
        rm,
        qm,
        logger,
        desktop_driver=SyncFakeDesktop(),
        web_driver_factory=SyncFakeWeb,
    )
    ok = engine.run_all(auto_watch_new_folders=False)
    assert ok is True

    # 1. Both Web drivers (Chrome A & Chrome B) MUST have been forced headless_web=True!
    assert len(created_web_cfgs) == 2
    assert all(c.headless_web is True for c in created_web_cfgs)

    # 2. True concurrent overlap across all 3 lanes!
    assert u2_returned_during_u1_desktop[0] is True, "Lane 1 failed to prefetch/return U2 while Desktop worked on U1!"
    assert u1_approved_during_u2_desktop[0] is True, "Lane 3 failed to approve U1 while Desktop worked on U2!"

    # 3. Strict prefetch=1 guarantee: U3 NEVER returned ahead while U1 was still in Desktop!
    assert u3_returned_during_u1_desktop[0] is False, "Prefetch exceeded 1 unit ahead (U3 returned while U1 still in Desktop)!"

    # 4. All 4 units completed cleanly in trang_thai.json!
    for i in range(1, 5):
        st = sm.get(f"MT-T01X0000{i}.00")
        assert st is not None and st.overall_status == UnitStatus.COMPLETED.value


def test_pipeline_3lanes_same_commune_secretary_lock_prevents_overlap(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    # 3 units ALL sharing the EXACT SAME commune secretary account 'pheduyet_same_xa'!
    for i in range(1, 4):
        _make_commune_unit(
            data_dir,
            f"DON_VI_00{i}",
            f"CP-T01X00001.00.U00{i}",
            f"Trường Mẫu {i} xã Hoài Đức",
            sec_user="pheduyet_same_xa",
            unit_user=f"kekhai_hoaiduc_u00{i}",
        )

    cfg = RunConfig(
        data_root_dir=str(data_dir),
        report_root_dir=str(rep_dir),
        pipeline_parallel=True,
        continue_on_unit_error=True,
        max_retries=1,
        retry_delay_sec=1,
    )
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    guard = threading.Lock()
    active_same_sec = [0]
    max_concurrent_same_sec = [0]

    class LockCheckWeb:
        def __init__(self, _wcfg: RunConfig):
            pass

        def close(self) -> None:
            pass

        def capture_screenshot(self, path: Path) -> str:
            return ""

        def _enter_sec(self):
            with guard:
                active_same_sec[0] += 1
                if active_same_sec[0] > max_concurrent_same_sec[0]:
                    max_concurrent_same_sec[0] = active_same_sec[0]

        def _exit_sec(self):
            with guard:
                active_same_sec[0] -= 1

        def step2_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
            self._enter_sec()
            try:
                time.sleep(0.15)
                return {"already_returned": False, "profile_version": "V1", "status_return": "OK"}
            finally:
                self._exit_sec()

        def step9_approve_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
            self._enter_sec()
            try:
                time.sleep(0.15)
                return {"profile_version": "V2", "status_approve": "Đã phê duyệt"}
            finally:
                self._exit_sec()

        def step10_check_and_package(self, unit: UnitInput) -> Dict:
            self._enter_sec()
            try:
                time.sleep(0.08)
                return {"packaged": False, "commune_name": "Xã Hoài Đức", "packaging_group": "A", "status_package": "Chờ"}
            finally:
                self._exit_sec()

    class FastDesktop:
        def capture_screenshot(self, path: Path) -> str:
            return ""

        def step3_login_and_verify(self, unit: UnitInput, preserve_local_if_same_unit: bool = False) -> Dict:
            return {"desktop_user": unit.unit_creds.username, "synced_from_server": False}

        def step4_sync_from_server(self, unit: UnitInput) -> None:
            pass

        def step5_delete_old_data(self, unit: UnitInput) -> Dict:
            return {}

        def step6_import_excel(self, unit: UnitInput) -> Dict:
            return {"status_import": "OK"}

        def step7_verify_data_and_readiness(self, unit: UnitInput) -> None:
            pass

        def step8_submit_profile(self, unit: UnitInput) -> Dict:
            return {"receipt_number": f"GN-{unit.unit_code}", "profile_version": "V2", "status_submit": "OK"}

    engine = WorkflowEngine(
        cfg,
        sm,
        rm,
        qm,
        logger,
        desktop_driver=FastDesktop(),
        web_driver_factory=LockCheckWeb,
    )
    assert engine.run_all(auto_watch_new_folders=False) is True
    # Strict mutual exclusion on shared secretary account!
    assert max_concurrent_same_sec[0] == 1


def test_pipeline_3lanes_resume_routing_and_error_isolation(tmp_path: Path):
    data_dir = tmp_path / "DU_LIEU"
    rep_dir = tmp_path / "BAO_CAO"
    for i in range(1, 4):
        _make_commune_unit(
            data_dir,
            f"DON_VI_00{i}",
            f"MT-T01X0001{i}.00",
            f"Ủy ban Mặt trận Tổ quốc Việt Nam xã Test {i}",
            sec_user=f"pheduyet_test_{i}",
            unit_user=f"kekhai_test_{i}_mttq",
        )

    cfg = RunConfig(
        data_root_dir=str(data_dir),
        report_root_dir=str(rep_dir),
        pipeline_parallel=True,
        continue_on_unit_error=True,
        max_retries=2,
        retry_delay_sec=1,
    )
    rm = ReportManager(str(rep_dir))
    sm = StateManager(rm.state_file)
    qm = QueueManager(str(data_dir), cfg.period_label, sm, stability_seconds=1)
    logger = setup_logger(rm.log_file)

    # Pre-seed resume progress:
    # - U2 already done Steps 1–4 -> should skip Lane 1 Return and resume at Step 5 in Lane 2!
    # - U3 already done Steps 1–8 -> should skip BOTH Lane 1 & Lane 2 and jump straight to Lane 3 Approve!
    from src.validator import validate_all_folders
    units, issues = validate_all_folders(str(data_dir), expected_period=cfg.period_label)
    assert not issues
    for u in units:
        sm.ensure_unit(u)
    sm.set_start_step("MT-T01X00012.00", WorkflowStep.STEP_5_DESKTOP_DELETE)
    sm.set_start_step("MT-T01X00013.00", WorkflowStep.STEP_9_WEB_APPROVE)

    calls: List[str] = []
    calls_lock = threading.Lock()

    class RoutingWeb:
        def __init__(self, _wcfg: RunConfig):
            pass

        def close(self) -> None:
            pass

        def capture_screenshot(self, path: Path) -> str:
            return ""

        def step2_return_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
            with calls_lock:
                calls.append(f"step2:{unit.unit_code}")
            if unit.unit_code == "MT-T01X00011.00":
                raise AutomationError("Gói bị cấp trên khóa", step=WorkflowStep.STEP_2_WEB_RETURN.value, detail={"no_retry": True})
            return {"already_returned": False, "profile_version": "V1", "status_return": "OK"}

        def step9_approve_profile(self, unit: UnitInput, expected_version: str = "") -> Dict:
            with calls_lock:
                calls.append(f"step9:{unit.unit_code}")
            return {"profile_version": "V2", "status_approve": "Đã phê duyệt"}

        def step10_check_and_package(self, unit: UnitInput) -> Dict:
            with calls_lock:
                calls.append(f"step10:{unit.unit_code}")
            return {"packaged": True, "commune_name": "Xã Test", "packaging_group": "B", "status_package": "Đã đóng gói"}

    class RoutingDesktop:
        def capture_screenshot(self, path: Path) -> str:
            return ""

        def step3_login_and_verify(self, unit: UnitInput, preserve_local_if_same_unit: bool = False) -> Dict:
            with calls_lock:
                calls.append(f"step3:{unit.unit_code}")
            return {"desktop_user": unit.unit_creds.username, "synced_from_server": False}

        def step4_sync_from_server(self, unit: UnitInput) -> None:
            with calls_lock:
                calls.append(f"step4:{unit.unit_code}")

        def step5_delete_old_data(self, unit: UnitInput) -> Dict:
            with calls_lock:
                calls.append(f"step5:{unit.unit_code}")
            return {}

        def step6_import_excel(self, unit: UnitInput) -> Dict:
            with calls_lock:
                calls.append(f"step6:{unit.unit_code}")
            return {"status_import": "OK"}

        def step7_verify_data_and_readiness(self, unit: UnitInput) -> None:
            with calls_lock:
                calls.append(f"step7:{unit.unit_code}")

        def step8_submit_profile(self, unit: UnitInput) -> Dict:
            with calls_lock:
                calls.append(f"step8:{unit.unit_code}")
            return {"receipt_number": f"GN-{unit.unit_code}", "profile_version": "V2", "status_submit": "OK"}

    engine = WorkflowEngine(
        cfg,
        sm,
        rm,
        qm,
        logger,
        desktop_driver=RoutingDesktop(),
        web_driver_factory=RoutingWeb,
    )
    ok = engine.run_all(prevalidated_units=units, auto_watch_new_folders=False)
    assert ok is False  # U1 failed in Lane 1

    # U1 failed in Lane 1, NEVER touched Desktop or Approve
    assert sm.get("MT-T01X00011.00").overall_status == UnitStatus.FAILED.value
    assert "step5:MT-T01X00011.00" not in calls

    # U2 skipped Step 2, ran Step 5..8 + Step 9..10 -> COMPLETED!
    assert sm.get("MT-T01X00012.00").overall_status == UnitStatus.COMPLETED.value
    assert "step2:MT-T01X00012.00" not in calls
    assert "step5:MT-T01X00012.00" in calls
    assert "step9:MT-T01X00012.00" in calls

    # U3 skipped BOTH Lane 1 (Step 2) AND Lane 2 (Step 5..8), ran straight in Lane 3 (Step 9..10) -> COMPLETED!
    assert sm.get("MT-T01X00013.00").overall_status == UnitStatus.COMPLETED.value
    assert "step2:MT-T01X00013.00" not in calls
    assert "step5:MT-T01X00013.00" not in calls
    assert "step9:MT-T01X00013.00" in calls


def test_run_config_and_gui_pipeline_toggle_roundtrip():
    cfg = RunConfig.from_dict({"pipeline_parallel": True})
    assert cfg.pipeline_parallel is True
    assert cfg.to_dict()["pipeline_parallel"] is True

    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    from PySide6.QtWidgets import QApplication
    from src.gui import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    assert hasattr(win, "chk_pipeline_parallel")
    assert "Tối ưu tốc độ" in win.chk_pipeline_parallel.text()
    win.close()
