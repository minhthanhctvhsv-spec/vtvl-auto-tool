"""Sequential & 3-Lane Pipelined 10-step Workflow Engine with atomic state, safe resume, retries, and fail-fast halt."""
from dataclasses import replace
import logging
import queue
import threading
import time
from typing import Callable, Dict, List, Optional, Tuple

from .constants import ORDERED_STEPS, STEP_DISPLAY_NAMES, UnitStatus, WorkflowStep
from .desktop_driver import VTVLDesktopDriver
from .models import (
    AutomationError,
    EmergencyStopError,
    NetworkError,
    RunConfig,
    SessionExpiredError,
    UnitInput,
    UnitState,
)
from .queue_manager import QueueManager
from .report_exporter import ReportManager
from .state_manager import StateManager
from .validator import validate_all_folders, validate_unit_folder
from .web_driver import VTVLWebDriver


class WorkflowEngine:
    """Executes the strict 10-step workflow sequentially, one unit at a time."""

    def __init__(
        self,
        config: RunConfig,
        state_manager: StateManager,
        report_manager: ReportManager,
        queue_manager: QueueManager,
        logger: logging.Logger,
        web_driver: Optional[VTVLWebDriver] = None,
        desktop_driver: Optional[VTVLDesktopDriver] = None,
        web_driver_factory: Optional[Callable[[RunConfig], VTVLWebDriver]] = None,
        on_state_changed: Optional[Callable[[UnitState], None]] = None,
        on_queue_changed: Optional[Callable[[], None]] = None,
        on_engine_stopped: Optional[Callable[[bool, str], None]] = None,
    ):
        self.config = config
        self.state_manager = state_manager
        self.report_manager = report_manager
        self.queue_manager = queue_manager
        self.logger = logger
        self.web_driver = web_driver or VTVLWebDriver(config, logger)
        self.desktop_driver = desktop_driver or VTVLDesktopDriver(config, logger)
        self._web_driver_factory = web_driver_factory or (lambda cfg: VTVLWebDriver(cfg, self.logger))

        self.on_state_changed = on_state_changed
        self.on_queue_changed = on_queue_changed
        self.on_engine_stopped = on_engine_stopped

        self._stop_event = threading.Event()
        self._running_lock = threading.Lock()
        self._is_running = False
        self._last_scan_mono = 0.0
        self._reported_invalid_folders: set = set()
        self._secretary_locks_guard = threading.Lock()
        self._secretary_locks: Dict[str, threading.Lock] = {}

    def _get_secretary_lock(self, unit: UnitInput) -> threading.Lock:
        """Mutual-exclusion lock per lower secretary account so Chrome A (Return) and Chrome B (Approve)
        NEVER log into the exact same commune secretary simultaneously, while different communes run 100% in parallel.
        """
        raw = (unit.secretary_creds.username if unit.secretary_creds else "") or unit.unit_code
        key = raw.strip().casefold()
        with self._secretary_locks_guard:
            lock = self._secretary_locks.get(key)
            if lock is None:
                lock = threading.Lock()
                self._secretary_locks[key] = lock
            return lock

    @property
    def is_running(self) -> bool:
        return self._is_running

    def request_emergency_stop(self) -> None:
        self.logger.warning("!!! ĐÃ NHẬN LỆNH DỪNG KHẨN CẤP — dừng an toàn ngay tại điểm kiểm tra tiếp theo !!!")
        self._stop_event.set()

    def _check_stop(self) -> None:
        if self._stop_event.is_set():
            raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")

    def _emit_state(self, st: UnitState) -> None:
        if self.on_state_changed:
            try:
                self.on_state_changed(st)
            except Exception:
                pass

    def _emit_queue(self) -> None:
        if self.on_queue_changed:
            try:
                self.on_queue_changed()
            except Exception:
                pass

    def _capture_failure_screenshots(
        self,
        unit_code: str,
        step: str,
        *,
        web_driver_override: Optional[VTVLWebDriver] = None,
        capture_web: bool = True,
        capture_desktop: bool = True,
    ) -> str:
        paths = []
        if capture_web:
            active_web = web_driver_override or self.web_driver
            web_shot = self.report_manager.make_screenshot_path(unit_code, f"{step}_web")
            p1 = active_web.capture_screenshot(web_shot)
            if p1:
                paths.append(p1)

        if capture_desktop:
            desk_shot = self.report_manager.make_screenshot_path(unit_code, f"{step}_desktop")
            p2 = self.desktop_driver.capture_screenshot(desk_shot)
            if p2:
                paths.append(p2)
        return " ; ".join(paths)

    def _run_with_transient_retries(
        self,
        step: WorkflowStep,
        unit: UnitInput,
        action: Callable[[], object],
        reauth_target: str = "none",
        web_driver_override: Optional[VTVLWebDriver] = None,
    ):
        """Retry ONLY transient NetworkError or SessionExpiredError within max_retries.
        Business/validation/UI mismatch AutomationError halts immediately with zero silent skip.
        """
        attempts = max(1, int(self.config.max_retries))
        last_exc: Optional[Exception] = None
        active_web = web_driver_override or self.web_driver

        for attempt in range(1, attempts + 1):
            self._check_stop()
            try:
                return action()
            except EmergencyStopError:
                raise
            except SessionExpiredError as exc:
                last_exc = exc
                self.logger.warning(
                    f"[{unit.unit_code}][{step.value}] Phiên đăng nhập hết hạn (lần {attempt}/{attempts}): {exc}"
                )
                if attempt >= attempts:
                    break
                if reauth_target == "web":
                    active_web.ensure_logged_in(unit.secretary_creds, force_relogin=True, step=step.value)
                elif reauth_target == "web_upper" and unit.upper_secretary_creds is not None:
                    active_web.ensure_logged_in(unit.upper_secretary_creds, force_relogin=True, step=step.value)
                elif reauth_target == "desktop":
                    self.desktop_driver.step3_login_and_verify(unit)
                time.sleep(self.config.retry_delay_sec)
            except NetworkError as exc:
                last_exc = exc
                self.logger.warning(
                    f"[{unit.unit_code}][{step.value}] Lỗi mạng tạm thời (lần {attempt}/{attempts}): {exc}. "
                    f"Chờ {self.config.retry_delay_sec}s rồi thử lại..."
                )
                if attempt >= attempts:
                    break
                for _ in range(max(1, self.config.retry_delay_sec)):
                    self._check_stop()
                    time.sleep(1)
            except AutomationError:
                # Non-transient error -> NEVER skip or blindly retry
                raise

        assert last_exc is not None
        raise AutomationError(
            f"Thất bại sau {attempts} lần thử lại: {last_exc}",
            step=step.value,
        ) from last_exc

    def _poll_new_folders(self, force_immediate: bool = False) -> None:
        now = time.monotonic()
        if not force_immediate and (now - self._last_scan_mono) < max(1, self.config.watch_interval_sec):
            return
        self._last_scan_mono = now

        added, issues = self.queue_manager.scan_for_new_folders(force_immediate=force_immediate)
        if added:
            for u in added:
                self.logger.info(
                    f"[Hàng đợi] Phát hiện thư mục mới ổn định '{u.folder_name}' "
                    f"(Mã: {u.unit_code}) -> đã thêm vào cuối hàng đợi."
                )
            self._emit_queue()

        if issues:
            if self.config.continue_on_unit_error:
                new_issues = [i for i in issues if i.folder_name not in self._reported_invalid_folders]
                if new_issues:
                    for iss in new_issues:
                        self._reported_invalid_folders.add(iss.folder_name)
                        self.logger.warning(
                            f"[Hàng đợi] Thư mục mới '{iss.folder_name}' không hợp lệ ({iss.message}) -> bỏ qua, tiếp tục các đơn vị khác."
                        )
                    self.report_manager.save_error_detail(
                        unit_code="DYNAMIC_FOLDER",
                        step=WorkflowStep.STEP_1_VALIDATE.value,
                        error_message=f"Có {len(new_issues)} thư mục mới thêm vào không hợp lệ (đã bỏ qua để chạy tiếp).",
                        detail={"issues": [i.__dict__ for i in new_issues]},
                    )
            else:
                first = issues[0]
                raise AutomationError(
                    f"Thư mục mới thêm vào không hợp lệ ({first.folder_name}): {first.message}",
                    step=WorkflowStep.STEP_1_VALIDATE.value,
                    detail={"issues": [i.__dict__ for i in issues]},
                )

    def run_all(
        self,
        prevalidated_units: Optional[list] = None,
        auto_watch_new_folders: bool = True,
        excluded_folders: Optional[set] = None,
    ) -> bool:
        """Main sequential run loop. Returns True if all queued units completed without error."""
        if not self._running_lock.acquire(blocking=False):
            self.logger.warning("Tool đang chạy rồi — không cho phép chạy đồng thời.")
            return False

        self._is_running = True
        self._stop_event.clear()
        success = False
        final_msg = ""

        try:
            self._reported_invalid_folders.clear()
            preflight_issues = []

            # 1. Pre-flight validation of ALL folders before starting
            if prevalidated_units is None:
                self.logger.info("Bắt đầu kiểm tra đầu vào toàn bộ thư mục DU_LIEU trước khi chạy...")
                units, issues = validate_all_folders(
                    self.config.data_root_dir,
                    expected_period=self.config.period_label,
                    hierarchy_levels=self.config.hierarchy_levels,
                )
                if issues:
                    preflight_issues = issues
                    summary = "; ".join(f"[{i.folder_name}] {i.message}" for i in issues[:5])
                    self.report_manager.save_error_detail(
                        unit_code="PREFLIGHT",
                        step=WorkflowStep.STEP_1_VALIDATE.value,
                        error_message=f"Phát hiện {len(issues)} thư mục lỗi đầu vào: {summary}",
                        detail={"issues": [i.__dict__ for i in issues]},
                    )
                    if not self.config.continue_on_unit_error or not units:
                        raise AutomationError(
                            f"Phát hiện {len(issues)} lỗi đầu vào trước khi bắt đầu. Dừng toàn bộ tool! Chi tiết: {summary}",
                            step=WorkflowStep.STEP_1_VALIDATE.value,
                            detail={"issues": [i.__dict__ for i in issues]},
                        )
                    self.logger.warning(
                        f"Phát hiện {len(issues)} thư mục lỗi đầu vào ({summary}) -> bỏ qua các thư mục lỗi, tiếp tục chạy {len(units)} đơn vị hợp lệ."
                    )
            else:
                units = prevalidated_units

            enqueued, skipped = self.queue_manager.seed_units(units, excluded_folders=excluded_folders)
            self.logger.info(
                f"Đã nạp hàng đợi: {enqueued} đơn vị cần xử lý, {skipped} đơn vị đã hoàn thành trước đó (bỏ qua)."
            )
            self._emit_queue()

            completed_in_run = 0
            failed_in_run = []

            use_pipeline = bool(self.config.pipeline_parallel) and (enqueued >= 2 or auto_watch_new_folders)
            if use_pipeline:
                completed_in_run, failed_in_run = self._run_pipeline_3lanes(
                    auto_watch_new_folders=auto_watch_new_folders,
                )
            else:
                # 2. Sequential FIFO processing (strictly ONE unit at a time)
                while True:
                    self._check_stop()
                    if auto_watch_new_folders:
                        self._poll_new_folders(force_immediate=False)

                    unit = self.queue_manager.pop_next()
                    if unit is None:
                        # Wait briefly if user is currently copying a new folder (pending stability)
                        pending = self.queue_manager.pending_stability_names() if auto_watch_new_folders else []
                        if pending:
                            self.logger.info(
                                f"Đang chờ thư mục mới ổn định để nạp vào hàng đợi: {', '.join(pending)}..."
                            )
                            for _ in range(max(2, self.config.folder_stability_sec)):
                                self._check_stop()
                                time.sleep(1)
                            self._poll_new_folders(force_immediate=False)
                            unit = self.queue_manager.pop_next()
                        if unit is None:
                            break

                    max_unit_attempts = max(1, int(self.config.max_retries))
                    unit_succeeded = False
                    last_unit_exc: Optional[AutomationError] = None

                    for unit_attempt in range(1, max_unit_attempts + 1):
                        self._check_stop()
                        try:
                            self._process_single_unit(unit)
                            unit_succeeded = True
                            break
                        except EmergencyStopError:
                            raise
                        except AutomationError as exc:
                            last_unit_exc = exc
                            # Clean up any leftover Windows File Open dialog & Chrome before retry or next unit
                            try:
                                if hasattr(self.desktop_driver, "_dismiss_stale_file_dialog_if_any"):
                                    self.desktop_driver._dismiss_stale_file_dialog_if_any()
                            except Exception:
                                pass
                            try:
                                if hasattr(self.web_driver, "close"):
                                    self.web_driver.close()
                            except Exception:
                                pass

                            if (exc.detail or {}).get("no_retry"):
                                self.logger.warning(
                                    f"!!! ĐƠN VỊ '{unit.unit_code}' ({unit.folder_name}) gặp lỗi tài khoản/khóa tạm thời "
                                    f"tại [{exc.step}] -> KHÔNG thử lại lặp để tránh bị khóa 15 phút!"
                                )
                                break

                            if unit_attempt < max_unit_attempts:
                                wait_sec = max(1, int(self.config.retry_delay_sec))
                                self.logger.warning(
                                    f"!!! ĐƠN VỊ '{unit.unit_code}' ({unit.folder_name}) LỖI TẠI [{exc.step}] "
                                    f"(lần {unit_attempt}/{max_unit_attempts}): {exc.message} "
                                    f"-> Chờ {wait_sec}s rồi chạy lại đơn vị này (lần {unit_attempt + 1}/{max_unit_attempts})..."
                                )
                                for _ in range(wait_sec):
                                    self._check_stop()
                                    time.sleep(1)
                                continue
                        finally:
                            # Always close Playwright Chrome right after finishing/attempting each unit
                            try:
                                if hasattr(self.web_driver, "close"):
                                    self.web_driver.close()
                            except Exception:
                                pass

                    if unit_succeeded:
                        completed_in_run += 1
                        self.report_manager.export_excel(self.state_manager.all_states())
                        self._emit_queue()
                    else:
                        assert last_unit_exc is not None
                        self.report_manager.save_error_detail(
                            unit_code=last_unit_exc.detail.get("unit_code", unit.unit_code),
                            step=last_unit_exc.step,
                            error_message=last_unit_exc.message,
                            detail=last_unit_exc.detail,
                            screenshot_path=last_unit_exc.screenshot_path,
                        )
                        self.report_manager.export_excel(self.state_manager.all_states())
                        self._emit_queue()

                        if not self.config.continue_on_unit_error:
                            raise last_unit_exc

                        failed_in_run.append((unit.unit_code, unit.folder_name, last_unit_exc.step, last_unit_exc.message))
                        self.logger.error(
                            f"!!! ĐƠN VỊ '{unit.unit_code}' ({unit.folder_name}) VẪN LỖI SAU {max_unit_attempts}/{max_unit_attempts} LẦN "
                            f"TẠI [{last_unit_exc.step}]: {last_unit_exc.message} "
                            f"-> Đã lưu lỗi & ảnh chụp, tự động chuyển sang đơn vị tiếp theo!"
                        )
                        continue

            self.report_manager.export_excel(self.state_manager.all_states())
            if failed_in_run or preflight_issues:
                parts = []
                if failed_in_run:
                    preview = "; ".join(f"{code} ({folder}) [{step}]" for code, folder, step, _ in failed_in_run[:8])
                    if len(failed_in_run) > 8:
                        preview += f" ... (+{len(failed_in_run) - 8} đơn vị)"
                    parts.append(f"{len(failed_in_run)} đơn vị lỗi khi chạy: {preview}")
                if preflight_issues:
                    parts.append(f"{len(preflight_issues)} thư mục lỗi đầu vào")
                final_msg = (
                    f"Đã chạy hết hàng đợi: {completed_in_run} đơn vị hoàn thành | "
                    + " ; ".join(parts)
                    + ". Chi tiết lỗi & ảnh chụp lưu tại BAO_CAO\\ket_qua.xlsx và BAO_CAO\\loi\\."
                )
                self.logger.warning(final_msg)
                success = False
                return False

            success = True
            final_msg = f"Đã xử lý hoàn tất toàn bộ {completed_in_run} đơn vị trong hàng đợi (0 lỗi)."
            self.logger.info(final_msg)
            return True

        except EmergencyStopError as exc:
            final_msg = str(exc)
            self.logger.warning(final_msg)
            self.report_manager.export_excel(self.state_manager.all_states())
            return False

        except AutomationError as exc:
            final_msg = f"DỪNG TOÀN BỘ DO LỖI [{exc.step}]: {exc.message}"
            self.logger.error(final_msg)
            self.report_manager.save_error_detail(
                unit_code=exc.detail.get("unit_code", "SYSTEM"),
                step=exc.step,
                error_message=exc.message,
                detail=exc.detail,
                screenshot_path=exc.screenshot_path,
            )
            self.report_manager.export_excel(self.state_manager.all_states())
            return False

        except Exception as exc:
            final_msg = f"DỪNG TOÀN BỘ DO LỖI KHÔNG MONG MUỐN: {exc}"
            self.logger.exception(final_msg)
            self.report_manager.save_error_detail(
                unit_code="SYSTEM",
                step="UNEXPECTED",
                error_message=str(exc),
            )
            self.report_manager.export_excel(self.state_manager.all_states())
            return False

        finally:
            try:
                if hasattr(self.web_driver, "close"):
                    self.web_driver.close()
            except Exception:
                pass
            self._is_running = False
            self._running_lock.release()
            if self.on_engine_stopped:
                try:
                    self.on_engine_stopped(success, final_msg)
                except Exception:
                    pass

    def _process_single_unit(self, unit: UnitInput) -> None:
        """Execute Steps 1–10 sequentially for ONE unit, resuming safely from last confirmed step."""
        st = self.state_manager.ensure_unit(unit)
        if st.overall_status == UnitStatus.COMPLETED.value:
            self.logger.info(f"[{unit.unit_code}] Đã hoàn thành trước đó -> bỏ qua.")
            return

        next_step = self.state_manager.next_step_for(
            unit.unit_code,
            hierarchy_levels=self.config.hierarchy_levels,
        )
        if next_step is None:
            st = self.state_manager.mark_unit_completed(unit.unit_code)
            self._emit_state(st)
            return

        self.logger.info(
            f"================ BẮT ĐẦU ĐƠN VỊ: {unit.unit_code} | {unit.excel_meta.unit_name} "
            f"| Thư mục: {unit.folder_name} | Bắt đầu từ: {STEP_DISPLAY_NAMES[next_step]} ================"
        )

        # Resume safety: if resuming at a Desktop step (Steps 4–8) after a previous stop/restart,
        # ensure Desktop App is logged into THIS exact unit before continuing!
        desktop_resume_steps = {
            WorkflowStep.STEP_4_DESKTOP_SYNC,
            WorkflowStep.STEP_5_DESKTOP_DELETE,
            WorkflowStep.STEP_6_DESKTOP_IMPORT,
            WorkflowStep.STEP_7_DESKTOP_VERIFY,
            WorkflowStep.STEP_8_DESKTOP_SUBMIT,
        }
        if next_step in desktop_resume_steps:
            preserve_local = next_step in {
                WorkflowStep.STEP_6_DESKTOP_IMPORT,
                WorkflowStep.STEP_7_DESKTOP_VERIFY,
                WorkflowStep.STEP_8_DESKTOP_SUBMIT,
            }
            self.logger.info(
                f"[{unit.unit_code}] Tiếp tục từ {next_step.value}: kiểm tra lại phiên đăng nhập Desktop App cho đúng đơn vị..."
            )
            login_res = self._run_with_transient_retries(
                WorkflowStep.STEP_3_DESKTOP_LOGIN,
                unit,
                lambda: self.desktop_driver.step3_login_and_verify(
                    unit, preserve_local_if_same_unit=preserve_local
                ),
                reauth_target="desktop",
            )
            # CRITICAL SAFETY RULE: if resuming at STEP_6, STEP_7, or STEP_8 triggered a fresh login +
            # 'Cập nhật từ máy chủ', OLD server data just overwrote local machine data!
            # We MUST wipe old server data (Step 5) and re-import the new Excel (Step 6) before Step 7/8
            # so we NEVER accidentally submit stale server data!
            if (
                preserve_local
                and isinstance(login_res, dict)
                and login_res.get("synced_from_server")
            ):
                to_invalidate = {WorkflowStep.STEP_5_DESKTOP_DELETE.value}
                if next_step in {WorkflowStep.STEP_7_DESKTOP_VERIFY, WorkflowStep.STEP_8_DESKTOP_SUBMIT}:
                    to_invalidate.add(WorkflowStep.STEP_6_DESKTOP_IMPORT.value)
                    to_invalidate.add(WorkflowStep.STEP_7_DESKTOP_VERIFY.value)
                removed_steps = self.state_manager.invalidate_steps(unit.unit_code, to_invalidate)
                if removed_steps:
                    self.logger.warning(
                        f"[{unit.unit_code}] Vừa đăng nhập mới & cập nhật dữ liệu từ máy chủ trước {next_step.value} "
                        f"-> tự động chạy lại từ Bước 5 (xóa dữ liệu máy chủ vừa kéo về & nạp lại Excel mới) để tránh nộp nhầm dữ liệu cũ!"
                    )
                    st = self.state_manager.get(unit.unit_code)
                    assert st is not None

        for step in ORDERED_STEPS:
            self._check_stop()
            if step.value in st.completed_steps:
                continue
            if step == WorkflowStep.STEP_2A_WEB_UPPER_RETURN:
                if self.config.hierarchy_levels < 3 or WorkflowStep.STEP_2_WEB_RETURN.value in st.completed_steps:
                    continue

            st = self.state_manager.mark_step_started(unit.unit_code, step)
            self._emit_state(st)
            self.logger.info(f"[{unit.unit_code}] >>> {STEP_DISPLAY_NAMES[step]}")

            try:
                self._execute_step(step, unit, st)
                st = self.state_manager.get(unit.unit_code)
                assert st is not None
                self._emit_state(st)
            except EmergencyStopError:
                st = self.state_manager.mark_unit_stopped(unit.unit_code)
                self._emit_state(st)
                raise
            except AutomationError as exc:
                shot = exc.screenshot_path or self._capture_failure_screenshots(unit.unit_code, step.value)
                detail = dict(exc.detail or {})
                detail.setdefault("unit_code", unit.unit_code)
                detail.setdefault("folder_name", unit.folder_name)
                st = self.state_manager.mark_unit_failed(
                    unit.unit_code,
                    step=step.value,
                    error_message=exc.message,
                    error_detail=detail,
                    screenshot_path=shot,
                )
                self._emit_state(st)
                raise AutomationError(
                    exc.message,
                    step=step.value,
                    detail=detail,
                    screenshot_path=shot,
                ) from exc
            except Exception as exc:
                shot = self._capture_failure_screenshots(unit.unit_code, step.value)
                detail = {"unit_code": unit.unit_code, "folder_name": unit.folder_name, "exception_type": type(exc).__name__}
                st = self.state_manager.mark_unit_failed(
                    unit.unit_code,
                    step=step.value,
                    error_message=str(exc),
                    error_detail=detail,
                    screenshot_path=shot,
                )
                self._emit_state(st)
                raise AutomationError(
                    str(exc),
                    step=step.value,
                    detail=detail,
                    screenshot_path=shot,
                ) from exc

        st = self.state_manager.mark_unit_completed(unit.unit_code)
        self._emit_state(st)
        self.logger.info(f"================ HOÀN THÀNH ĐƠN VỊ: {unit.unit_code} ================")

    # ------------------------------------------------------------------
    # 3-LANE PARALLEL PIPELINE ('Tối ưu tốc độ'):
    #   Lane 1 (Chrome A headless 1920x1080): Prefetch & Return N+1 (Steps 1-2)
    #   Lane 2 (Desktop App full-screen):     Continuous Data Entry N (Steps 3-8)
    #   Lane 3 (Chrome B headless 1920x1080): Approve & Package N-1 (Steps 9-10)
    # ------------------------------------------------------------------
    def _run_pipeline_steps(
        self,
        unit: UnitInput,
        steps: List[WorkflowStep],
        *,
        lane_tag: str,
        web_driver_override: Optional[VTVLWebDriver] = None,
        capture_web: bool = False,
        capture_desktop: bool = False,
        is_desktop_stage: bool = False,
    ) -> None:
        st = self.state_manager.ensure_unit(unit)
        if st.overall_status == UnitStatus.COMPLETED.value:
            return

        if is_desktop_stage:
            next_step = self.state_manager.next_step_for(
                unit.unit_code,
                hierarchy_levels=self.config.hierarchy_levels,
            )
            desktop_resume_steps = {
                WorkflowStep.STEP_4_DESKTOP_SYNC,
                WorkflowStep.STEP_5_DESKTOP_DELETE,
                WorkflowStep.STEP_6_DESKTOP_IMPORT,
                WorkflowStep.STEP_7_DESKTOP_VERIFY,
                WorkflowStep.STEP_8_DESKTOP_SUBMIT,
            }
            if next_step in desktop_resume_steps:
                preserve_local = next_step in {
                    WorkflowStep.STEP_6_DESKTOP_IMPORT,
                    WorkflowStep.STEP_7_DESKTOP_VERIFY,
                    WorkflowStep.STEP_8_DESKTOP_SUBMIT,
                }
                self.logger.info(
                    f"[{lane_tag}][{unit.unit_code}] Tiếp tục từ {next_step.value}: kiểm tra lại phiên đăng nhập Desktop App..."
                )
                login_res = self._run_with_transient_retries(
                    WorkflowStep.STEP_3_DESKTOP_LOGIN,
                    unit,
                    lambda: self.desktop_driver.step3_login_and_verify(
                        unit, preserve_local_if_same_unit=preserve_local
                    ),
                    reauth_target="desktop",
                )
                if (
                    preserve_local
                    and isinstance(login_res, dict)
                    and login_res.get("synced_from_server")
                ):
                    to_invalidate = {WorkflowStep.STEP_5_DESKTOP_DELETE.value}
                    if next_step in {WorkflowStep.STEP_7_DESKTOP_VERIFY, WorkflowStep.STEP_8_DESKTOP_SUBMIT}:
                        to_invalidate.add(WorkflowStep.STEP_6_DESKTOP_IMPORT.value)
                        to_invalidate.add(WorkflowStep.STEP_7_DESKTOP_VERIFY.value)
                    removed_steps = self.state_manager.invalidate_steps(unit.unit_code, to_invalidate)
                    if removed_steps:
                        self.logger.warning(
                            f"[{lane_tag}][{unit.unit_code}] Vừa đăng nhập mới & cập nhật máy chủ trước {next_step.value} "
                            f"-> tự chạy lại từ Bước 5 để tránh nộp nhầm dữ liệu cũ!"
                        )

        for step in steps:
            self._check_stop()
            st = self.state_manager.get(unit.unit_code)
            assert st is not None
            if step.value in st.completed_steps:
                continue
            if step == WorkflowStep.STEP_2A_WEB_UPPER_RETURN:
                if self.config.hierarchy_levels < 3 or WorkflowStep.STEP_2_WEB_RETURN.value in st.completed_steps:
                    continue

            st = self.state_manager.mark_step_started(unit.unit_code, step)
            self._emit_state(st)
            self.logger.info(f"[{lane_tag}][{unit.unit_code}] >>> {STEP_DISPLAY_NAMES[step]}")

            try:
                self._execute_step(step, unit, st, web_driver_override=web_driver_override)
                st = self.state_manager.get(unit.unit_code)
                assert st is not None
                self._emit_state(st)
            except EmergencyStopError:
                st = self.state_manager.mark_unit_stopped(unit.unit_code)
                self._emit_state(st)
                raise
            except AutomationError as exc:
                shot = exc.screenshot_path or self._capture_failure_screenshots(
                    unit.unit_code,
                    step.value,
                    web_driver_override=web_driver_override,
                    capture_web=capture_web,
                    capture_desktop=capture_desktop,
                )
                detail = dict(exc.detail or {})
                detail.setdefault("unit_code", unit.unit_code)
                detail.setdefault("folder_name", unit.folder_name)
                st = self.state_manager.mark_unit_failed(
                    unit.unit_code,
                    step=step.value,
                    error_message=exc.message,
                    error_detail=detail,
                    screenshot_path=shot,
                )
                self._emit_state(st)
                raise AutomationError(
                    exc.message,
                    step=step.value,
                    detail=detail,
                    screenshot_path=shot,
                ) from exc
            except Exception as exc:
                shot = self._capture_failure_screenshots(
                    unit.unit_code,
                    step.value,
                    web_driver_override=web_driver_override,
                    capture_web=capture_web,
                    capture_desktop=capture_desktop,
                )
                detail = {
                    "unit_code": unit.unit_code,
                    "folder_name": unit.folder_name,
                    "exception_type": type(exc).__name__,
                }
                st = self.state_manager.mark_unit_failed(
                    unit.unit_code,
                    step=step.value,
                    error_message=str(exc),
                    error_detail=detail,
                    screenshot_path=shot,
                )
                self._emit_state(st)
                raise AutomationError(
                    str(exc),
                    step=step.value,
                    detail=detail,
                    screenshot_path=shot,
                ) from exc

    def _run_pipeline_stage_with_retries(
        self,
        unit: UnitInput,
        steps: List[WorkflowStep],
        *,
        lane_tag: str,
        web_driver_override: Optional[VTVLWebDriver] = None,
        capture_web: bool = False,
        capture_desktop: bool = False,
        is_desktop_stage: bool = False,
        use_secretary_lock: bool = False,
    ) -> Tuple[bool, Optional[AutomationError]]:
        max_attempts = max(1, int(self.config.max_retries))
        last_exc: Optional[AutomationError] = None

        for attempt in range(1, max_attempts + 1):
            self._check_stop()
            sec_lock = self._get_secretary_lock(unit) if use_secretary_lock else None
            if sec_lock is not None:
                while not sec_lock.acquire(timeout=0.25):
                    self._check_stop()
            try:
                self._run_pipeline_steps(
                    unit,
                    steps,
                    lane_tag=lane_tag,
                    web_driver_override=web_driver_override,
                    capture_web=capture_web,
                    capture_desktop=capture_desktop,
                    is_desktop_stage=is_desktop_stage,
                )
                return True, None
            except EmergencyStopError:
                raise
            except AutomationError as exc:
                last_exc = exc
                if is_desktop_stage:
                    try:
                        if hasattr(self.desktop_driver, "_dismiss_stale_file_dialog_if_any"):
                            self.desktop_driver._dismiss_stale_file_dialog_if_any()
                    except Exception:
                        pass
                if web_driver_override is not None:
                    try:
                        if hasattr(web_driver_override, "close"):
                            web_driver_override.close()
                    except Exception:
                        pass

                if (exc.detail or {}).get("no_retry"):
                    self.logger.warning(
                        f"!!! [{lane_tag}] ĐƠN VỊ '{unit.unit_code}' gặp lỗi tài khoản/khóa tạm thời "
                        f"tại [{exc.step}] -> KHÔNG thử lại lặp để tránh khóa 15 phút!"
                    )
                    break

                if attempt < max_attempts:
                    wait_sec = max(1, int(self.config.retry_delay_sec))
                    self.logger.warning(
                        f"!!! [{lane_tag}] ĐƠN VỊ '{unit.unit_code}' LỖI TẠI [{exc.step}] "
                        f"(lần {attempt}/{max_attempts}): {exc.message} "
                        f"-> Chờ {wait_sec}s rồi thử lại (lần {attempt + 1}/{max_attempts})..."
                    )
                    # Release secretary lock during retry backoff so the other lane isn't starved
                    if sec_lock is not None:
                        sec_lock.release()
                        sec_lock = None
                    for _ in range(wait_sec):
                        self._check_stop()
                        time.sleep(1)
                    continue
            finally:
                if web_driver_override is not None:
                    try:
                        if hasattr(web_driver_override, "close"):
                            web_driver_override.close()
                    except Exception:
                        pass
                if sec_lock is not None:
                    sec_lock.release()

        return False, last_exc

    def _run_pipeline_3lanes(self, auto_watch_new_folders: bool) -> Tuple[int, list]:
        """Run the 3-lane assembly-line pipeline ('Tối ưu tốc độ'):
        - Lane 1 (Chrome A headless 1920x1080): Prefetches & returns strictly up to 1 unit ahead (N+1).
        - Lane 2 (Desktop App full-screen on caller thread): Continuously processes Steps 3-8.
        - Lane 3 (Chrome B headless 1920x1080): Immediately approves & packages Steps 9-10.
        """
        self.logger.info(
            "⚡ [Tối ưu tốc độ] Kích hoạt chế độ dây chuyền 3 làn song song: "
            "Làn 1 Trả trước N+1 (Chrome A ẩn 1920×1080) | "
            "Làn 2 Nhập liệu liên tục (App Desktop toàn màn hình) | "
            "Làn 3 Duyệt & Đóng gói (Chrome B ẩn 1920×1080)."
        )
        pipeline_web_cfg = replace(self.config, headless_web=True)
        sentinel = object()

        # Semaphore(2): 1 unit currently inside Desktop App + at most 1 unit prefetched ready in to_desktop_q (N+1)!
        prefetch_slots = threading.Semaphore(2)
        to_desktop_q: "queue.Queue[object]" = queue.Queue()
        to_approve_q: "queue.Queue[object]" = queue.Queue()

        res_lock = threading.Lock()
        completed_count = [0]
        failed_in_run: List[Tuple[str, str, str, str]] = []
        fatal_errors: List[Exception] = []
        user_stopped = [False]

        stage1_steps = [
            WorkflowStep.STEP_1_VALIDATE,
            WorkflowStep.STEP_2A_WEB_UPPER_RETURN,
            WorkflowStep.STEP_2_WEB_RETURN,
        ]
        stage2_steps = [
            WorkflowStep.STEP_3_DESKTOP_LOGIN,
            WorkflowStep.STEP_4_DESKTOP_SYNC,
            WorkflowStep.STEP_5_DESKTOP_DELETE,
            WorkflowStep.STEP_6_DESKTOP_IMPORT,
            WorkflowStep.STEP_7_DESKTOP_VERIFY,
            WorkflowStep.STEP_8_DESKTOP_SUBMIT,
        ]
        stage3_steps = [
            WorkflowStep.STEP_9_WEB_APPROVE,
            WorkflowStep.STEP_10_WEB_PACKAGE,
        ]
        desktop_step_set = set(stage2_steps)
        approve_step_set = set(stage3_steps)

        def _record_unit_failure(lane_tag: str, unit: UnitInput, exc: AutomationError) -> bool:
            """Save error report & decide whether pipeline must fail-fast. Returns True if fatal abort."""
            self.report_manager.save_error_detail(
                unit_code=exc.detail.get("unit_code", unit.unit_code),
                step=exc.step,
                error_message=exc.message,
                detail=exc.detail,
                screenshot_path=exc.screenshot_path,
            )
            self.report_manager.export_excel(self.state_manager.all_states())
            self._emit_queue()

            if not self.config.continue_on_unit_error:
                with res_lock:
                    if not fatal_errors:
                        fatal_errors.append(exc)
                self._stop_event.set()
                return True

            with res_lock:
                failed_in_run.append((unit.unit_code, unit.folder_name, exc.step, exc.message))
            self.logger.error(
                f"!!! [{lane_tag}] ĐƠN VỊ '{unit.unit_code}' ({unit.folder_name}) LỖI TẠI [{exc.step}]: "
                f"{exc.message} -> Đã lưu lỗi & ảnh chụp, các làn khác tiếp tục chạy!"
            )
            return False

        def _lane1_web_return() -> None:
            web_ret = self._web_driver_factory(pipeline_web_cfg)
            try:
                while not self._stop_event.is_set():
                    # Acquire prefetch permit BEFORE popping/returning next unit -> strictly max 1 ahead (N+1)!
                    got_slot = False
                    while not self._stop_event.is_set():
                        if prefetch_slots.acquire(timeout=0.25):
                            got_slot = True
                            break
                    if not got_slot or self._stop_event.is_set():
                        if got_slot:
                            prefetch_slots.release()
                        break

                    try:
                        if auto_watch_new_folders:
                            self._poll_new_folders(force_immediate=False)
                        unit = self.queue_manager.pop_next()
                        if unit is None:
                            pending = self.queue_manager.pending_stability_names() if auto_watch_new_folders else []
                            if pending:
                                self.logger.info(
                                    f"[Làn 1-Trả] Đang chờ thư mục mới ổn định: {', '.join(pending)}..."
                                )
                                for _ in range(max(2, self.config.folder_stability_sec)):
                                    if self._stop_event.is_set():
                                        break
                                    time.sleep(1)
                                if not self._stop_event.is_set():
                                    self._poll_new_folders(force_immediate=False)
                                    unit = self.queue_manager.pop_next()
                        if unit is None:
                            prefetch_slots.release()
                            break

                        st = self.state_manager.ensure_unit(unit)
                        if st.overall_status == UnitStatus.COMPLETED.value:
                            prefetch_slots.release()
                            continue

                        next_step = self.state_manager.next_step_for(
                            unit.unit_code,
                            hierarchy_levels=self.config.hierarchy_levels,
                        )
                        if next_step is None:
                            st = self.state_manager.mark_unit_completed(unit.unit_code)
                            self._emit_state(st)
                            with res_lock:
                                completed_count[0] += 1
                            self.report_manager.export_excel(self.state_manager.all_states())
                            self._emit_queue()
                            prefetch_slots.release()
                            continue

                        # Already past Step 8 -> route straight to Lane 3 (Approve), don't tie up Desktop slot!
                        if next_step in approve_step_set:
                            self.logger.info(
                                f"[Làn 1-Trả][{unit.unit_code}] Đã hoàn thành tới Bước 8 -> chuyển thẳng sang Làn 3 (Duyệt Web)."
                            )
                            prefetch_slots.release()
                            to_approve_q.put(unit)
                            continue

                        # Already past Step 2 -> route straight to Lane 2 (Desktop), holding prefetch slot
                        if next_step in desktop_step_set:
                            self.logger.info(
                                f"[Làn 1-Trả][{unit.unit_code}] Đã trả hồ sơ trước đó -> chuyển thẳng sang Làn 2 (App Desktop, {STEP_DISPLAY_NAMES[next_step]})."
                            )
                            to_desktop_q.put((unit, True))
                            continue

                        self.logger.info(
                            f"================ [Làn 1-Trả] BẮT ĐẦU: {unit.unit_code} | {unit.excel_meta.unit_name} ================"
                        )
                        ok, exc = self._run_pipeline_stage_with_retries(
                            unit,
                            stage1_steps,
                            lane_tag="Làn 1-Trả",
                            web_driver_override=web_ret,
                            capture_web=True,
                            capture_desktop=False,
                            is_desktop_stage=False,
                            use_secretary_lock=True,
                        )
                        if ok:
                            self.logger.info(
                                f"[Làn 1-Trả][{unit.unit_code}] Đã trả hồ sơ xong -> sẵn sàng cho Làn 2 (App Desktop)."
                            )
                            to_desktop_q.put((unit, True))
                        else:
                            prefetch_slots.release()
                            assert exc is not None
                            if _record_unit_failure("Làn 1-Trả", unit, exc):
                                break
                    except EmergencyStopError:
                        prefetch_slots.release()
                        user_stopped[0] = True
                        break
                    except AutomationError as exc:
                        prefetch_slots.release()
                        with res_lock:
                            if not fatal_errors:
                                fatal_errors.append(exc)
                        self._stop_event.set()
                        break
                    except Exception as exc:
                        prefetch_slots.release()
                        with res_lock:
                            if not fatal_errors:
                                fatal_errors.append(exc)
                        self._stop_event.set()
                        break
            finally:
                try:
                    if hasattr(web_ret, "close"):
                        web_ret.close()
                except Exception:
                    pass
                to_desktop_q.put(sentinel)

        def _lane3_web_approve() -> None:
            web_app = self._web_driver_factory(pipeline_web_cfg)
            try:
                while True:
                    if self._stop_event.is_set():
                        break
                    try:
                        item = to_approve_q.get(timeout=0.3)
                    except queue.Empty:
                        continue
                    if item is sentinel:
                        break
                    unit: UnitInput = item  # type: ignore[assignment]
                    try:
                        self.logger.info(
                            f"================ [Làn 3-Duyệt] BẮT ĐẦU: {unit.unit_code} | {unit.excel_meta.unit_name} ================"
                        )
                        ok, exc = self._run_pipeline_stage_with_retries(
                            unit,
                            stage3_steps,
                            lane_tag="Làn 3-Duyệt",
                            web_driver_override=web_app,
                            capture_web=True,
                            capture_desktop=False,
                            is_desktop_stage=False,
                            use_secretary_lock=True,
                        )
                        if ok:
                            st = self.state_manager.mark_unit_completed(unit.unit_code)
                            self._emit_state(st)
                            with res_lock:
                                completed_count[0] += 1
                            self.report_manager.export_excel(self.state_manager.all_states())
                            self._emit_queue()
                            self.logger.info(
                                f"================ [Làn 3-Duyệt] HOÀN THÀNH ĐƠN VỊ: {unit.unit_code} ================"
                            )
                        else:
                            assert exc is not None
                            if _record_unit_failure("Làn 3-Duyệt", unit, exc):
                                break
                    except EmergencyStopError:
                        user_stopped[0] = True
                        break
                    except Exception as exc:
                        with res_lock:
                            if not fatal_errors:
                                fatal_errors.append(exc)
                        self._stop_event.set()
                        break
            finally:
                try:
                    if hasattr(web_app, "close"):
                        web_app.close()
                except Exception:
                    pass

        t_lane1 = threading.Thread(target=_lane1_web_return, name="VTVL-Lane1-WebReturn", daemon=True)
        t_lane3 = threading.Thread(target=_lane3_web_approve, name="VTVL-Lane3-WebApprove", daemon=True)
        t_lane1.start()
        t_lane3.start()

        # Lane 2 (Desktop App) runs directly on the caller's worker thread so Windows UIA/COM STA behaves 100% identically!
        try:
            while True:
                if self._stop_event.is_set():
                    break
                try:
                    item = to_desktop_q.get(timeout=0.3)
                except queue.Empty:
                    continue
                if item is sentinel:
                    break
                unit, holds_slot = item  # type: ignore[misc]
                try:
                    self.logger.info(
                        f"================ [Làn 2-App] BẮT ĐẦU: {unit.unit_code} | {unit.excel_meta.unit_name} ================"
                    )
                    ok, exc = self._run_pipeline_stage_with_retries(
                        unit,
                        stage2_steps,
                        lane_tag="Làn 2-App",
                        web_driver_override=None,
                        capture_web=False,
                        capture_desktop=True,
                        is_desktop_stage=True,
                        use_secretary_lock=False,
                    )
                    if ok:
                        self.logger.info(
                            f"[Làn 2-App][{unit.unit_code}] Đã giao nộp xong (Bước 8) -> đẩy sang Làn 3 (Duyệt Web) và chuyển ngay đơn vị kế tiếp!"
                        )
                        to_approve_q.put(unit)
                    else:
                        assert exc is not None
                        if _record_unit_failure("Làn 2-App", unit, exc):
                            break
                except EmergencyStopError:
                    user_stopped[0] = True
                    break
                except Exception as exc:
                    with res_lock:
                        if not fatal_errors:
                            fatal_errors.append(exc)
                    self._stop_event.set()
                    break
                finally:
                    if holds_slot:
                        prefetch_slots.release()
        finally:
            t_lane1.join(timeout=30.0)
            to_approve_q.put(sentinel)
            t_lane3.join(timeout=180.0)

        # Propagate fatal Fail-Fast error BEFORE EmergencyStop so real error is never masked!
        if fatal_errors:
            raise fatal_errors[0]
        if self._stop_event.is_set() or user_stopped[0]:
            raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")

        return completed_count[0], failed_in_run

    def _execute_step(
        self,
        step: WorkflowStep,
        unit: UnitInput,
        st: UnitState,
        web_driver_override: Optional[VTVLWebDriver] = None,
    ) -> None:
        active_web = web_driver_override or self.web_driver
        if step == WorkflowStep.STEP_1_VALIDATE:
            # Re-verify folder & Excel right before touching external systems
            fresh = validate_unit_folder(
                path_obj := __import__("pathlib").Path(unit.folder_path),
                expected_period=self.config.period_label,
                hierarchy_levels=self.config.hierarchy_levels,
            )
            if fresh.unit_code != unit.unit_code:
                raise AutomationError(
                    f"Mã đơn vị thay đổi bất thường ({unit.unit_code} -> {fresh.unit_code}) tại {path_obj}.",
                    step=step.value,
                )
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                unit_name=fresh.excel_meta.unit_name,
                excel_file=fresh.excel_meta.file_name,
                excel_period=fresh.excel_meta.period_text,
            )

        elif step == WorkflowStep.STEP_2A_WEB_UPPER_RETURN:
            if self.config.hierarchy_levels < 3 or unit.upper_secretary_creds is None:
                return
            try:
                res = self._run_with_transient_retries(
                    step,
                    unit,
                    lambda: active_web.step2a_upper_return_profile(unit),
                    reauth_target="web_upper",
                    web_driver_override=active_web,
                )
            finally:
                # Always close Upper Secretary browser session cleanly before logging into Lower Secretary (Step 2B)
                try:
                    if hasattr(active_web, "close"):
                        active_web.close()
                except Exception:
                    pass
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                status_upper_return=res.get("status_return", "Đã trả lại thành công"),
            )

        elif step == WorkflowStep.STEP_2_WEB_RETURN:
            res = self._run_with_transient_retries(
                step,
                unit,
                lambda: active_web.step2_return_profile(unit, expected_version=st.profile_version),
                reauth_target="web",
                web_driver_override=active_web,
            )
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                profile_version=res.get("profile_version", st.profile_version),
                status_return=res.get("status_return", "Đã trả lại thành công"),
            )

        elif step == WorkflowStep.STEP_3_DESKTOP_LOGIN:
            self._run_with_transient_retries(
                step,
                unit,
                lambda: self.desktop_driver.step3_login_and_verify(unit),
                reauth_target="desktop",
            )
            self.state_manager.mark_step_completed(unit.unit_code, step)

        elif step == WorkflowStep.STEP_4_DESKTOP_SYNC:
            self._run_with_transient_retries(
                step,
                unit,
                lambda: self.desktop_driver.step4_sync_from_server(unit),
                reauth_target="desktop",
            )
            self.state_manager.mark_step_completed(unit.unit_code, step)

        elif step == WorkflowStep.STEP_5_DESKTOP_DELETE:
            self._run_with_transient_retries(
                step,
                unit,
                lambda: self.desktop_driver.step5_delete_old_data(unit),
                reauth_target="desktop",
            )
            self.state_manager.mark_step_completed(unit.unit_code, step)

        elif step == WorkflowStep.STEP_6_DESKTOP_IMPORT:
            res = self._run_with_transient_retries(
                step,
                unit,
                lambda: self.desktop_driver.step6_import_excel(unit),
                reauth_target="desktop",
            )
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                status_import=res.get("status_import", "Đã nhập và kết chuyển"),
            )

        elif step == WorkflowStep.STEP_7_DESKTOP_VERIFY:
            self._run_with_transient_retries(
                step,
                unit,
                lambda: self.desktop_driver.step7_verify_data_and_readiness(unit),
                reauth_target="desktop",
            )
            self.state_manager.mark_step_completed(unit.unit_code, step)

        elif step == WorkflowStep.STEP_8_DESKTOP_SUBMIT:
            res = self._run_with_transient_retries(
                step,
                unit,
                lambda: self.desktop_driver.step8_submit_profile(unit),
                reauth_target="desktop",
            )
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                receipt_number=res.get("receipt_number", ""),
                profile_version=res.get("profile_version", st.profile_version),
                status_submit=res.get("status_submit", "Giao nộp thành công"),
            )

        elif step == WorkflowStep.STEP_9_WEB_APPROVE:
            res = self._run_with_transient_retries(
                step,
                unit,
                lambda: active_web.step9_approve_profile(unit, expected_version=st.profile_version),
                reauth_target="web",
                web_driver_override=active_web,
            )
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                profile_version=res.get("profile_version", st.profile_version),
                status_approve=res.get("status_approve", "Đã phê duyệt"),
            )

        elif step == WorkflowStep.STEP_10_WEB_PACKAGE:
            res = self._run_with_transient_retries(
                step,
                unit,
                lambda: active_web.step10_check_and_package(unit),
                reauth_target="web",
                web_driver_override=active_web,
            )
            self.state_manager.mark_step_completed(
                unit.unit_code,
                step,
                commune_name=res.get("commune_name", ""),
                packaging_group=res.get("packaging_group", st.packaging_group),
                status_package=res.get("status_package", ""),
            )
