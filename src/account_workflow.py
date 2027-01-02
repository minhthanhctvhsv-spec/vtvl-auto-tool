"""Unified orchestrator for Mode 1 (Lấy & đổi TK/MK) and Mode 3 Phases 1–2.

Key guarantees:
  - 100% local Excel (.xlsx) input/output via AccountExcelStore (zero Google Sheets).
  - Smart Chrome Debug (9222) skip: if 0 accounts need a temp password reset, does NOT
    require Chrome Debug to be open!
  - Persist-before-close: temp password is written atomically to Excel BEFORE closing the
    one-time modal; if Excel is open/locked, stops immediately leaving the modal OPEN!
  - Fixed channels per production VTVL rules:
      * Secretary (pheduyet): changed on isolated incognito Web Keycloak (deduplicated per commune).
      * Data-entry (kekhai): changed ONLY on Desktop App (vtvl-desktop.exe), auto-logging out
        immediately after each success so the next account starts cleanly on Login screen!
  - PA1 applied-password sync: final working password (including reuse suffix !, &, $, #) is
    written into BOTH Applied_Password AND the live MK đơn vị / MK bí thư column in Excel,
    and propagated across ALL rows sharing that TK bí thư!
"""
from __future__ import annotations

import logging
import threading
from collections import Counter
from dataclasses import dataclass
from typing import Callable, Dict, List, Optional, Sequence, Set

from .account_excel_store import AccountExcelStore, now_vn_timestamp
from .account_models import (
    AccountProcessStatus,
    AccountResolveResult,
    AccountRow,
    AdminWebError,
    ExcelWriteAbortError,
    NotLoggedInError,
    OrgLookupStatus,
    PasswordChangeResult,
    TempPwdOutcome,
    WebAccountStatus,
)
from .admin_web_driver import AdminWebDriver
from .constants import DEFAULT_ADMIN_CDP_URL, DEFAULT_WEB_URL
from .desktop_driver import VTVLDesktopDriver
from .logger_setup import SecretMaskingFilter, get_secret_masker, mask_password_summary
from .models import EmergencyStopError, RunConfig
from .password_strategy import PasswordStrategy
from .web_password_changer import WebSecretaryPasswordChanger


@dataclass
class AccountSetupSummary:
    temp_pwd_counts: Dict[str, int]
    pheduyet_change_counts: Dict[str, int]
    kekhai_change_counts: Dict[str, int]
    stopped_early: bool = False
    error_message: str = ""

    @property
    def summary_text(self) -> str:
        return (
            f"Lấy MK tạm: {self.temp_pwd_counts} | "
            f"Đổi MK Bí thư (Web): {self.pheduyet_change_counts} | "
            f"Đổi MK Nhập liệu (App): {self.kekhai_change_counts}"
        )


class AccountWorkflowEngine:
    """Runs Mode 1 operations (temp-pwd retrieval, Web/Desktop password changes, account/org lookup)."""

    def __init__(
        self,
        config: RunConfig,
        logger: logging.Logger,
        admin_driver: Optional[AdminWebDriver] = None,
        web_changer: Optional[WebSecretaryPasswordChanger] = None,
        desktop_driver: Optional[VTVLDesktopDriver] = None,
        masker: Optional[SecretMaskingFilter] = None,
        on_excel_updated: Optional[Callable[[], None]] = None,
        on_status: Optional[Callable[[str], None]] = None,
    ):
        self.config = config
        self.logger = logger
        self.masker = masker or get_secret_masker()
        if config.admin_password:
            self.masker.register_secret(config.admin_password)
        self.admin_driver = admin_driver or AdminWebDriver(
            cdp_url=config.admin_cdp_url or DEFAULT_ADMIN_CDP_URL,
            logger=logger,
            masker=self.masker,
            on_status=on_status,
            admin_username=config.admin_username,
            admin_password=config.admin_password,
        )
        self.web_changer = web_changer or WebSecretaryPasswordChanger(
            login_url=config.web_url or DEFAULT_WEB_URL,
            headless=config.headless_web,
            logger=logger,
            masker=self.masker,
        )
        self.desktop_driver = desktop_driver or VTVLDesktopDriver(config, logger)
        self.on_excel_updated = on_excel_updated

        self._stop_event = threading.Event()
        self._is_running = False

    @property
    def is_running(self) -> bool:
        return self._is_running

    def request_stop(self) -> None:
        self._stop_event.set()
        self.logger.warning("!!! Đã nhận lệnh DỪNG KHẨN CẤP — sẽ dừng ngay sau thao tác hiện tại !!!")

    def _check_stop(self) -> None:
        if self._stop_event.is_set():
            raise EmergencyStopError("Người dùng đã kích hoạt nút Dừng khẩn cấp.")

    def _notify_updated(self) -> None:
        if self.on_excel_updated:
            try:
                self.on_excel_updated()
            except Exception:
                pass

    # ------------------------------------------------------------------
    # Utility 1: Tự dò TK (F / K) từ /nguoi-dung (không reset MK)
    # ------------------------------------------------------------------
    def run_resolve_accounts(
        self,
        excel_path: str,
        sheet_name: Optional[str] = None,
        use_secretary: bool = True,
        filter_ward: Optional[str] = None,
        overwrite: bool = False,
        dry_run: bool = False,
        selected_row_indices: Optional[Sequence[int]] = None,
        excluded_row_indices: Optional[Sequence[int]] = None,
    ) -> List[AccountResolveResult]:
        self._stop_event.clear()
        self._is_running = True
        store = AccountExcelStore(excel_path, logger=self.logger)
        results: List[AccountResolveResult] = []
        try:
            resolved_sheet, rows = store.load_rows(sheet_name)
            store.ensure_output_columns(resolved_sheet, dry_run=dry_run)
            sel_set: Optional[Set[int]] = set(selected_row_indices) if selected_row_indices is not None else None
            excl_set: Set[int] = set(excluded_row_indices or ())
            fw = (filter_ward or "").strip()
            target_rows: List[AccountRow] = []
            for r in rows:
                if r.row_index in excl_set:
                    continue
                if sel_set is not None:
                    if r.row_index not in sel_set:
                        continue
                elif fw and not store._ward_filter_matches(r.ward, fw):
                    continue
                need_f = overwrite or not r.kekhai_username.strip()
                need_k = use_secretary and (overwrite or not r.pheduyet_username.strip())
                if (need_f or need_k) and (r.ward or r.unit_name or r.doc_code):
                    target_rows.append(r)

            if not target_rows:
                self.logger.info("[Tự dò TK] Tất cả các dòng đều đã có đủ tên tài khoản.")
                return results

            self.admin_driver.connect(auto_launch=True, stop_event=self._stop_event)
            self.admin_driver.ensure_users_page_ready(stop_event=self._stop_event)
            self.logger.info("[Tự dò TK] Bắt đầu dò TK cho %d dòng (sheet='%s')...", len(target_rows), resolved_sheet)

            # Batch optimization: pre-fetch all needed secretary (pheduyet) accounts in 1 dropdown switch
            # instead of toggling role filter 3 times per row (cuts 40-row lookup from ~15 min down to ~2 min!).
            if use_secretary and hasattr(self.admin_driver, "prefetch_pheduyet_for_wards"):
                wards_need_k = [
                    r.ward.strip()
                    for r in target_rows
                    if r.ward.strip() and (overwrite or not r.pheduyet_username.strip())
                ]
                if wards_need_k:
                    self.admin_driver.prefetch_pheduyet_for_wards(wards_need_k, stop_event=self._stop_event)

            for idx, row in enumerate(target_rows, start=1):
                self._check_stop()
                self.logger.info("[%d/%d] Dò TK hàng %d (%s | %s)...", idx, len(target_rows), row.row_index, row.ward, row.unit_name)
                try:
                    res = self.admin_driver.resolve_accounts_for_row(
                        row=row,
                        use_secretary=use_secretary,
                        overwrite=overwrite,
                        dry_run=dry_run,
                        timestamp=now_vn_timestamp(),
                        reset_role_filter=False,
                    )
                except TypeError:
                    # Backward compatibility with custom/mock admin drivers in unit tests
                    res = self.admin_driver.resolve_accounts_for_row(
                        row=row,
                        use_secretary=use_secretary,
                        overwrite=overwrite,
                        dry_run=dry_run,
                        timestamp=now_vn_timestamp(),
                    )
                store.write_resolved_accounts(res, overwrite=overwrite, dry_run=dry_run)
                results.append(res)
                self._notify_updated()

            counts = Counter(r.status.value for r in results)
            self.logger.info("[Tự dò TK] Hoàn tất: %s", dict(counts))
            return results
        finally:
            try:
                if hasattr(self.admin_driver, "select_role_filter"):
                    self.admin_driver.select_role_filter("all")
            except Exception:
                pass
            self.admin_driver.close()
            self._is_running = False

    # ------------------------------------------------------------------
    # Utility 2: Lấy Mã cơ quan (/to-chuc) -> cột D
    # ------------------------------------------------------------------
    def run_fetch_org_codes(
        self,
        excel_path: str,
        sheet_name: Optional[str] = None,
        filter_ward: Optional[str] = None,
        overwrite: bool = False,
        dry_run: bool = False,
        selected_row_indices: Optional[Sequence[int]] = None,
        excluded_row_indices: Optional[Sequence[int]] = None,
    ) -> Dict[str, int]:
        self._stop_event.clear()
        self._is_running = True
        store = AccountExcelStore(excel_path, logger=self.logger)
        counts: Counter[str] = Counter()
        try:
            resolved_sheet, rows = store.load_rows(sheet_name)
            store.ensure_output_columns(resolved_sheet, dry_run=dry_run)
            sel_set: Optional[Set[int]] = set(selected_row_indices) if selected_row_indices is not None else None
            excl_set: Set[int] = set(excluded_row_indices or ())
            fw = (filter_ward or "").strip()
            target_rows = [
                r
                for r in rows
                if r.unit_name
                and r.row_index not in excl_set
                and (overwrite or not r.doc_code)
                and (
                    (r.row_index in sel_set)
                    if sel_set is not None
                    else (not fw or store._ward_filter_matches(r.ward, fw))
                )
            ]
            if not target_rows:
                self.logger.info("[Lấy Mã cơ quan] Tất cả các dòng đều đã có Mã hồ sơ (cột D).")
                return dict(counts)

            self.admin_driver.connect(auto_launch=True, stop_event=self._stop_event)
            self.admin_driver.ensure_org_tree_page_ready(stop_event=self._stop_event)
            self.logger.info("[Lấy Mã cơ quan] Đang tra /to-chuc cho %d dòng...", len(target_rows))

            for idx, row in enumerate(target_rows, start=1):
                self._check_stop()
                self.logger.info("[%d/%d] Tra Mã cơ quan hàng %d: '%s' (%s)...", idx, len(target_rows), row.row_index, row.unit_name, row.ward)
                lookup = self.admin_driver.lookup_org_code(row.unit_name, row.ward)
                if lookup.status == OrgLookupStatus.FOUND:
                    st = AccountProcessStatus.DRY_RUN if dry_run else AccountProcessStatus.ORG_CODE_UPDATED
                elif lookup.status == OrgLookupStatus.AMBIGUOUS:
                    st = AccountProcessStatus.ORG_CODE_AMBIGUOUS
                elif lookup.status == OrgLookupStatus.NOT_FOUND:
                    st = AccountProcessStatus.ORG_CODE_NOT_FOUND
                else:
                    st = AccountProcessStatus.WEB_ERROR
                store.write_org_code(
                    row_index=row.row_index,
                    sheet_name=resolved_sheet,
                    org_code=lookup.org_code,
                    status=st,
                    note=lookup.note,
                    timestamp=now_vn_timestamp(),
                    overwrite=overwrite,
                    dry_run=dry_run,
                )
                counts[st.value] += 1
                self._notify_updated()

            self.logger.info("[Lấy Mã cơ quan] Hoàn tất: %s", dict(counts))
            return dict(counts)
        finally:
            self.admin_driver.close()
            self._is_running = False

    # ------------------------------------------------------------------
    # Main Mode 1 Flow: Phase 1 (Temp Pwd) -> Phase 2A (Web BT) -> Phase 2B (App ĐV)
    # ------------------------------------------------------------------
    def run_account_setup(
        self,
        excel_path: str,
        sheet_name: Optional[str] = None,
        use_secretary: bool = True,
        filter_ward: Optional[str] = None,
        retry_failed: bool = False,
        dry_run: bool = False,
        must_change_reset: bool = False,
        selected_row_indices: Optional[Sequence[int]] = None,
        excluded_row_indices: Optional[Sequence[int]] = None,
        force_rerun_completed: bool = False,
        account_scope: str = "BOTH",
        skip_temp_pwd: bool = False,
        reset_before_run: bool = False,
    ) -> AccountSetupSummary:
        self._stop_event.clear()
        self._is_running = True
        store = AccountExcelStore(excel_path, logger=self.logger)
        strategy = PasswordStrategy()

        tp_counts: Counter[str] = Counter()
        bt_counts: Counter[str] = Counter()
        kk_counts: Counter[str] = Counter()

        scope = (account_scope or "BOTH").strip().upper()
        if scope not in ("BOTH", "PHEDUYET_ONLY", "KEKHAI_ONLY"):
            scope = "BOTH"

        try:
            resolved_sheet, _header_row, _col_map = store.ensure_output_columns(sheet_name, dry_run=dry_run)

            if reset_before_run and selected_row_indices:
                store.reset_rows_for_rerun(
                    row_indices=selected_row_indices,
                    scope=scope,
                    clear_temp_pwd=not skip_temp_pwd,
                    sheet_name=resolved_sheet,
                    dry_run=dry_run,
                )
                self._notify_updated()

            if use_secretary and not force_rerun_completed:
                store.sync_existing_commune_passwords(sheet_name=resolved_sheet, dry_run=dry_run)

            # ============ PHASE 1: Get temp passwords on Admin Web (CDP 9222) ============
            if skip_temp_pwd:
                tp_targets = []
                self.logger.info(
                    "=== PHA 1: Bỏ qua lấy MK tạm theo yêu cầu (sử dụng trực tiếp MK hiện có trong Excel). ==="
                )
            else:
                _, tp_targets = store.fetch_temp_pwd_targets(
                    sheet_name=resolved_sheet,
                    use_secretary=use_secretary,
                    retry_failed=retry_failed,
                    filter_ward=filter_ward,
                    force_reset_existing_pwd=force_rerun_completed,
                    selected_row_indices=selected_row_indices,
                    excluded_row_indices=excluded_row_indices,
                    force_rerun_completed=force_rerun_completed,
                    account_scope=scope,
                )

            if tp_targets:
                self.logger.info(
                    "=== PHA 1: LẤY MẬT KHẨU TẠM (%d tài khoản cần lấy trên /nguoi-dung) ===",
                    len(tp_targets),
                )
                self.admin_driver.connect(auto_launch=True, stop_event=self._stop_event)
                try:
                    self.admin_driver.ensure_users_page_ready(stop_event=self._stop_event)
                    for idx, target in enumerate(tp_targets, start=1):
                        self._check_stop()
                        self.logger.info(
                            "[Pha 1 | %d/%d] Kiểm tra TK [%s] '%s' (hàng %s)...",
                            idx,
                            len(tp_targets),
                            target.account_type,
                            target.username,
                            target.row_indices,
                        )
                        try:
                            matched, exact_matches = self.admin_driver.find_exact_user(target.username)
                        except AdminWebError as exc:
                            out = TempPwdOutcome(
                                username=target.username,
                                account_type=target.account_type,
                                row_indices=target.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.WEB_ERROR,
                                note=f"[{target.account_type}] {target.username}: {exc}",
                                timestamp=now_vn_timestamp(),
                            )
                            store.write_temp_password_outcome(out, dry_run=dry_run)
                            tp_counts[out.status.value] += 1
                            self._notify_updated()
                            continue

                        if len(exact_matches) == 0:
                            out = TempPwdOutcome(
                                username=target.username,
                                account_type=target.account_type,
                                row_indices=target.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.NOT_FOUND,
                                note=f"[{target.account_type}] Không tìm thấy đúng tên đăng nhập '{target.username}' trên /nguoi-dung.",
                                timestamp=now_vn_timestamp(),
                            )
                            store.write_temp_password_outcome(out, dry_run=dry_run)
                            tp_counts[out.status.value] += 1
                            self._notify_updated()
                            continue

                        if len(exact_matches) > 1 or matched is None:
                            out = TempPwdOutcome(
                                username=target.username,
                                account_type=target.account_type,
                                row_indices=target.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.AMBIGUOUS_MATCH,
                                note=f"[{target.account_type}] Tìm thấy {len(exact_matches)} dòng trùng '{target.username}' trên /nguoi-dung.",
                                timestamp=now_vn_timestamp(),
                            )
                            store.write_temp_password_outcome(out, dry_run=dry_run)
                            tp_counts[out.status.value] += 1
                            self._notify_updated()
                            continue

                        if matched.status == WebAccountStatus.INACTIVE:
                            out = TempPwdOutcome(
                                username=target.username,
                                account_type=target.account_type,
                                row_indices=target.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.SKIPPED_INACTIVE,
                                note=f"[{target.account_type}] Tài khoản '{target.username}' đang Ngừng sử dụng ({matched.status_raw}).",
                                timestamp=now_vn_timestamp(),
                            )
                            store.write_temp_password_outcome(out, dry_run=dry_run)
                            tp_counts[out.status.value] += 1
                            self._notify_updated()
                            continue

                        if matched.status == WebAccountStatus.MUST_CHANGE and not (must_change_reset or force_rerun_completed):
                            out = TempPwdOutcome(
                                username=target.username,
                                account_type=target.account_type,
                                row_indices=target.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.SKIPPED_MUST_CHANGE,
                                note=f"[{target.account_type}] '{target.username}' đang 'Phải đổi mật khẩu' (bỏ qua để không ghi đè MK tạm cũ; tích Reset lại nếu muốn đặt lại).",
                                timestamp=now_vn_timestamp(),
                            )
                            store.write_temp_password_outcome(out, dry_run=dry_run)
                            tp_counts[out.status.value] += 1
                            self._notify_updated()
                            continue

                        if dry_run:
                            tp_counts[AccountProcessStatus.DRY_RUN.value] += 1
                            self.logger.info("[DRY-RUN] Sẽ đặt lại MK tạm cho [%s] '%s'", target.account_type, target.username)
                            continue

                        def _persist_before_close(temp_pwd: str, _t=target) -> None:
                            self.masker.register_secret(temp_pwd)
                            out_ok = TempPwdOutcome(
                                username=_t.username,
                                account_type=_t.account_type,
                                row_indices=_t.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.SUCCESS,
                                temp_password=temp_pwd,
                                note=f"Đã lấy MK tạm [{_t.account_type}] ({mask_password_summary(temp_pwd)}).",
                                timestamp=now_vn_timestamp(),
                            )
                            try:
                                store.write_temp_password_outcome(out_ok, dry_run=False)
                            except Exception as write_exc:
                                self.logger.critical(
                                    "LỖI NGHIÊM TRỌNG: Ghi MK tạm cho '%s' vào Excel thất bại (%s). "
                                    "DỪNG NGAY VÀ GIỮ NGUYÊN POPUP 'Mật khẩu tạm thời' MỞ để không mất mật khẩu!",
                                    _t.username,
                                    write_exc,
                                )
                                raise ExcelWriteAbortError(str(write_exc)) from write_exc

                        try:
                            self.admin_driver.reset_password_and_read_temp(matched, _persist_before_close)
                            tp_counts[AccountProcessStatus.SUCCESS.value] += 1
                        except ExcelWriteAbortError:
                            tp_counts[AccountProcessStatus.EXCEL_WRITE_FAILED.value] += 1
                            raise
                        except AdminWebError as exc:
                            out_err = TempPwdOutcome(
                                username=target.username,
                                account_type=target.account_type,
                                row_indices=target.row_indices,
                                sheet_name=resolved_sheet,
                                status=AccountProcessStatus.WEB_ERROR,
                                note=f"[{target.account_type}] {target.username}: {exc}",
                                timestamp=now_vn_timestamp(),
                            )
                            store.write_temp_password_outcome(out_err, dry_run=False)
                            tp_counts[AccountProcessStatus.WEB_ERROR.value] += 1
                        self._notify_updated()
                finally:
                    self.admin_driver.close()
            else:
                self.logger.info(
                    "=== PHA 1: Bỏ qua lấy MK tạm (tất cả tài khoản đã có mật khẩu hoặc đã đổi xong -> không cần mở Chrome Quản trị 9222). ==="
                )

            # ============ PHASE 2A: Change Secretary (pheduyet) on Isolated Incognito Web ============
            if use_secretary and scope in ("BOTH", "PHEDUYET_ONLY"):
                _, bt_targets = store.fetch_password_change_targets(
                    account_type="pheduyet",
                    sheet_name=resolved_sheet,
                    retry_failed=retry_failed,
                    filter_ward=filter_ward,
                    selected_row_indices=selected_row_indices,
                    excluded_row_indices=excluded_row_indices,
                    force_rerun_completed=force_rerun_completed,
                )
                if bt_targets:
                    self.logger.info(
                        "=== PHA 2A: ĐỔI MẬT KHẨU BÍ THƯ TRÊN WEB ẨN DANH (%d tài khoản duy nhất) ===",
                        len(bt_targets),
                    )
                    if not dry_run:
                        self.web_changer.start()
                    try:
                        for idx, acc in enumerate(bt_targets, start=1):
                            self._check_stop()
                            self.logger.info(
                                "[Pha 2A | %d/%d] Đổi MK Bí thư '%s' (áp dụng cho %d dòng, %s)...",
                                idx,
                                len(bt_targets),
                                acc.username,
                                len(acc.row_indices),
                                acc.ward,
                            )
                            res = self.web_changer.process_account(acc, strategy=strategy, dry_run=dry_run)
                            store.write_password_change_result(res, dry_run=dry_run)
                            bt_counts[res.status.value] += 1
                            self._notify_updated()
                    finally:
                        if not dry_run:
                            self.web_changer.close()
                else:
                    self.logger.info("=== PHA 2A: Không có TK Bí thư nào cần đổi mật khẩu. ===")
            else:
                self.logger.info("=== PHA 2A: Bỏ qua đổi MK Bí thư (phạm vi=%s). ===", scope)

            # ============ PHASE 2B: Change Data-Entry (kekhai) ONLY on Desktop App ============
            if scope in ("BOTH", "KEKHAI_ONLY"):
                _, kk_targets = store.fetch_password_change_targets(
                    account_type="kekhai",
                    sheet_name=resolved_sheet,
                    retry_failed=retry_failed,
                    filter_ward=filter_ward,
                    selected_row_indices=selected_row_indices,
                    excluded_row_indices=excluded_row_indices,
                    force_rerun_completed=force_rerun_completed,
                )
                if kk_targets:
                    self.logger.info(
                        "=== PHA 2B: ĐỔI MẬT KHẨU NHẬP LIỆU TRÊN DESKTOP APP (%d tài khoản) ===",
                        len(kk_targets),
                    )
                    for idx, acc in enumerate(kk_targets, start=1):
                        self._check_stop()
                        self.logger.info(
                            "[Pha 2B | %d/%d] Đổi MK Nhập liệu '%s' (hàng %d, %s)...",
                            idx,
                            len(kk_targets),
                            acc.username,
                            acc.row_index,
                            acc.unit_name,
                        )
                        res = self.desktop_driver.change_kekhai_password_flow(
                            account=acc,
                            strategy=strategy,
                            masker=self.masker,
                            dry_run=dry_run,
                        )
                        store.write_password_change_result(res, dry_run=dry_run)
                        kk_counts[res.status.value] += 1
                        self._notify_updated()
                else:
                    self.logger.info("=== PHA 2B: Không có TK Nhập liệu nào cần đổi mật khẩu. ===")
            else:
                self.logger.info("=== PHA 2B: Bỏ qua đổi MK Nhập liệu (phạm vi=%s). ===", scope)

            summary = AccountSetupSummary(
                temp_pwd_counts=dict(tp_counts),
                pheduyet_change_counts=dict(bt_counts),
                kekhai_change_counts=dict(kk_counts),
            )
            self.logger.info("HOÀN TẤT LẤY & ĐỔI TK/MK | %s", summary.summary_text)
            return summary

        except EmergencyStopError as exc:
            return AccountSetupSummary(
                temp_pwd_counts=dict(tp_counts),
                pheduyet_change_counts=dict(bt_counts),
                kekhai_change_counts=dict(kk_counts),
                stopped_early=True,
                error_message=str(exc),
            )
        except (NotLoggedInError, ExcelWriteAbortError, PermissionError, AdminWebError) as exc:
            self.logger.error("Dừng Chế độ 1: %s", exc)
            return AccountSetupSummary(
                temp_pwd_counts=dict(tp_counts),
                pheduyet_change_counts=dict(bt_counts),
                kekhai_change_counts=dict(kk_counts),
                stopped_early=True,
                error_message=str(exc),
            )
        finally:
            self._is_running = False
