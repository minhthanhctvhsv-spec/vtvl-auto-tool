"""Sequential FIFO queue with Mode-A dynamic folder watcher (stability wait + manual rescan)."""
import threading
import time
from collections import deque
from pathlib import Path
from typing import Deque, Dict, List, Optional, Set, Tuple

from .models import UnitInput, ValidationIssue
from .state_manager import StateManager
from .validator import natural_sort_key, resolve_data_root, validate_unit_folder


class QueueManager:
    def __init__(
        self,
        data_root_dir: str,
        expected_period: str,
        state_manager: StateManager,
        stability_seconds: int = 8,
        hierarchy_levels: int = 2,
    ):
        self.data_root = resolve_data_root(data_root_dir)
        self.expected_period = expected_period
        self.state_manager = state_manager
        self.stability_seconds = max(1, int(stability_seconds))
        self.hierarchy_levels = 3 if int(hierarchy_levels) == 3 else 2

        self._lock = threading.RLock()
        self._queue: Deque[UnitInput] = deque()
        self._known_folders: Set[str] = set()
        self._known_unit_codes: Dict[str, str] = {}
        # folder_name -> (fingerprint_tuple, first_stable_monotonic_time)
        self._pending_stability: Dict[str, Tuple[tuple, float]] = {}

    def seed_units(
        self,
        units: List[UnitInput],
        excluded_folders: Optional[Set[str]] = None,
    ) -> Tuple[int, int]:
        """Seed initial validated units into FIFO queue; skip already completed units.

        Returns (enqueued_count, skipped_completed_count).
        """
        with self._lock:
            self._queue.clear()
            self._known_folders.clear()
            self._known_unit_codes.clear()
            self._pending_stability.clear()
            if excluded_folders:
                self._known_folders.update(excluded_folders)

            enqueued = 0
            skipped = 0
            resume_first: List[UnitInput] = []
            normal_tail: List[UnitInput] = []

            for unit in units:
                self._known_folders.add(unit.folder_name)
                self._known_unit_codes[unit.unit_code.upper()] = unit.folder_name
                st = self.state_manager.ensure_unit(unit)
                if self.state_manager.is_completed(unit.unit_code):
                    skipped += 1
                    continue
                if st.overall_status in ("IN_PROGRESS", "FAILED", "STOPPED") or st.completed_steps:
                    resume_first.append(unit)
                else:
                    normal_tail.append(unit)
                enqueued += 1

            for u in resume_first + normal_tail:
                self._queue.append(u)

            return enqueued, skipped

    def _folder_fingerprint(self, folder: Path) -> tuple:
        items = []
        try:
            for p in sorted(folder.iterdir(), key=lambda x: x.name):
                if p.is_file():
                    stat = p.stat()
                    items.append((p.name, stat.st_size, int(stat.st_mtime)))
        except OSError:
            return ()
        return tuple(items)

    def scan_for_new_folders(
        self,
        force_immediate: bool = False,
    ) -> Tuple[List[UnitInput], List[ValidationIssue]]:
        """Detect new subfolders added to DU_LIEU/ during runtime (Mode A).

        - If force_immediate is False: waits until a new folder's file fingerprint
          remains unchanged for `stability_seconds` before validating & appending.
        - If force_immediate is True: validates all unseen folders immediately.
        """
        added: List[UnitInput] = []
        issues: List[ValidationIssue] = []

        if not self.data_root.exists() or not self.data_root.is_dir():
            return added, issues

        now_mono = time.monotonic()
        with self._lock:
            current_dirs = sorted(
                [p for p in self.data_root.iterdir() if p.is_dir() and not p.name.startswith(".")],
                key=lambda p: natural_sort_key(p.name),
            )
            current_names = {p.name for p in current_dirs}

            # Clean up deleted pending folders
            for stale in list(self._pending_stability.keys()):
                if stale not in current_names:
                    del self._pending_stability[stale]

            for folder in current_dirs:
                if folder.name in self._known_folders:
                    continue

                fp = self._folder_fingerprint(folder)
                if not force_immediate:
                    prev = self._pending_stability.get(folder.name)
                    if prev is None or prev[0] != fp or len(fp) == 0:
                        self._pending_stability[folder.name] = (fp, now_mono)
                        continue
                    if (now_mono - prev[1]) < self.stability_seconds:
                        continue

                # Folder is stable (or manually forced) -> validate strictly
                self._pending_stability.pop(folder.name, None)
                try:
                    unit = validate_unit_folder(
                        folder,
                        expected_period=self.expected_period,
                        hierarchy_levels=self.hierarchy_levels,
                    )
                    code_key = unit.unit_code.upper()
                    if code_key in self._known_unit_codes:
                        issues.append(
                            ValidationIssue(
                                folder_name=folder.name,
                                folder_path=str(folder),
                                message=(
                                    f"Thư mục mới '{folder.name}' trùng mã đơn vị '{unit.unit_code}' "
                                    f"với thư mục '{self._known_unit_codes[code_key]}'."
                                ),
                            )
                        )
                        continue

                    self._known_folders.add(folder.name)
                    self._known_unit_codes[code_key] = folder.name
                    self.state_manager.ensure_unit(unit)
                    if not self.state_manager.is_completed(unit.unit_code):
                        self._queue.append(unit)
                        added.append(unit)
                except Exception as exc:
                    issues.append(
                        ValidationIssue(
                            folder_name=folder.name,
                            folder_path=str(folder),
                            message=f"Thư mục mới '{folder.name}' không hợp lệ: {exc}",
                        )
                    )

        return added, issues

    def pop_next(self) -> Optional[UnitInput]:
        with self._lock:
            if not self._queue:
                return None
            return self._queue.popleft()

    def push_front(self, unit: UnitInput) -> None:
        with self._lock:
            self._queue.appendleft(unit)

    def remaining_count(self) -> int:
        with self._lock:
            return len(self._queue)

    def snapshot_queue(self) -> List[UnitInput]:
        with self._lock:
            return list(self._queue)

    def pending_stability_names(self) -> List[str]:
        with self._lock:
            return list(self._pending_stability.keys())
