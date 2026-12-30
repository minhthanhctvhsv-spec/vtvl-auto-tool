"""Self-updater powered by GitHub Releases (safe, preserves DU_LIEU, BAO_CAO, and config.json)."""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional, Tuple

from .constants import APP_VERSION, GITHUB_RELEASES_API, GITHUB_REPO, get_app_base_dir

USER_AGENT = f"VTVL-Auto-Tool/{APP_VERSION}"

# Folders/files NEVER overwritten when applying an update
PRESERVED_NAMES = {
    "DU_LIEU",
    "BAO_CAO",
    "config.json",
    "selectors_override.json",
    ".chrome-debug-profile",
    ".venv",
    ".git",
}


@dataclass
class ReleaseInfo:
    tag_name: str
    version: str
    title: str
    notes: str
    html_url: str
    portable_zip_url: str
    portable_zip_name: str
    portable_zip_size: int
    source_zip_url: str


def parse_version_tuple(version_str: str) -> Tuple[int, ...]:
    """Parse semantic version strings like 'v1.2.3', '1.1.0', 'v2.0' into integer tuples."""
    cleaned = (version_str or "").strip().lstrip("vV")
    nums = [int(x) for x in re.findall(r"\d+", cleaned)]
    return tuple(nums) if nums else (0,)


def is_newer_version(latest: str, current: str = APP_VERSION) -> bool:
    """Return True iff `latest` is strictly greater than `current`."""
    a = parse_version_tuple(latest)
    b = parse_version_tuple(current)
    max_len = max(len(a), len(b))
    a_pad = a + (0,) * (max_len - len(a))
    b_pad = b + (0,) * (max_len - len(b))
    return a_pad > b_pad


def check_latest_release(
    api_url: str = GITHUB_RELEASES_API,
    timeout_sec: int = 15,
) -> ReleaseInfo:
    """Query GitHub Releases API for the latest release metadata."""
    req = urllib.request.Request(
        api_url,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": USER_AGENT,
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            raise RuntimeError(
                f"Chưa có bản phát hành (Release) nào trên GitHub ({GITHUB_REPO})."
            ) from exc
        raise RuntimeError(f"Không kết nối được GitHub (HTTP {exc.code}): {exc.reason}") from exc
    except Exception as exc:
        raise RuntimeError(f"Không kiểm tra được bản cập nhật từ GitHub: {exc}") from exc

    tag = str(data.get("tag_name") or "").strip()
    version = tag.lstrip("vV") or "0.0.0"
    title = str(data.get("name") or tag).strip()
    notes = str(data.get("body") or "").strip()
    html_url = str(data.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases").strip()
    source_zip_url = str(data.get("zipball_url") or "").strip()

    portable_url = ""
    portable_name = ""
    portable_size = 0
    assets = data.get("assets") or []
    # Prefer a Portable .zip asset
    for asset in assets:
        name = str(asset.get("name") or "")
        if name.lower().endswith(".zip"):
            portable_url = str(asset.get("browser_download_url") or "")
            portable_name = name
            portable_size = int(asset.get("size") or 0)
            if "portable" in name.lower():
                break

    return ReleaseInfo(
        tag_name=tag,
        version=version,
        title=title,
        notes=notes,
        html_url=html_url,
        portable_zip_url=portable_url,
        portable_zip_name=portable_name,
        portable_zip_size=portable_size,
        source_zip_url=source_zip_url,
    )


def download_file_with_progress(
    url: str,
    dest_path: Path,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    timeout_sec: int = 120,
) -> Path:
    """Download a file from URL to dest_path, invoking progress_cb(downloaded_bytes, total_bytes)."""
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    tmp_dest = dest_path.with_suffix(dest_path.suffix + ".part")
    with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
        total = int(resp.headers.get("Content-Length") or 0)
        downloaded = 0
        with open(tmp_dest, "wb") as f:
            while True:
                chunk = resp.read(256 * 1024)
                if not chunk:
                    break
                f.write(chunk)
                downloaded += len(chunk)
                if progress_cb:
                    try:
                        progress_cb(downloaded, total)
                    except Exception:
                        pass
    os.replace(tmp_dest, dest_path)
    return dest_path


def _locate_extracted_root(extract_dir: Path, marker_file: str) -> Path:
    """Locate the directory inside extract_dir that directly contains `marker_file`."""
    if (extract_dir / marker_file).exists():
        return extract_dir
    for child in extract_dir.iterdir():
        if child.is_dir() and (child / marker_file).exists():
            return child
    raise RuntimeError(f"Gói cập nhật không hợp lệ: không tìm thấy '{marker_file}' bên trong file ZIP.")


def download_and_stage_update(
    release: ReleaseInfo,
    progress_cb: Optional[Callable[[int, int], None]] = None,
) -> Tuple[Path, bool]:
    """Download and verify the update archive into %TEMP%/vtvl_auto_update.
    Returns (extracted_app_root, is_frozen_exe_mode).
    """
    is_frozen = bool(getattr(sys, "frozen", False))
    dl_url = release.portable_zip_url if is_frozen else (release.source_zip_url or release.portable_zip_url)
    if not dl_url:
        raise RuntimeError(
            f"Bản phát hành {release.tag_name} không có tệp tải về phù hợp. "
            f"Hãy tải thủ công tại: {release.html_url}"
        )

    stage_root = Path(tempfile.gettempdir()) / "vtvl_auto_update"
    if stage_root.exists():
        shutil.rmtree(stage_root, ignore_errors=True)
    stage_root.mkdir(parents=True, exist_ok=True)

    zip_path = stage_root / (release.portable_zip_name or f"update_{release.version}.zip")
    download_file_with_progress(dl_url, zip_path, progress_cb=progress_cb)

    with zipfile.ZipFile(zip_path, "r") as zf:
        bad = zf.testzip()
        if bad is not None:
            raise RuntimeError(f"Tệp cập nhật tải về bị hỏng ({bad}). Vui lòng thử lại.")
        extract_dir = stage_root / "extracted"
        zf.extractall(extract_dir)

    marker = "VTVL_Auto_Tool.exe" if is_frozen else "main.py"
    payload_root = _locate_extracted_root(extract_dir, marker)
    return payload_root, is_frozen


def launch_self_update_and_exit_script(
    payload_root: Path,
    is_frozen: bool,
    target_dir: Optional[Path] = None,
) -> Path:
    """Apply update safely (preserving DU_LIEU, BAO_CAO, config.json, selectors_override.json):
    - In frozen .exe mode: spawns a detached Windows .bat updater that waits for current PID to exit,
      replaces VTVL_Auto_Tool.exe + _internal + docs, and relaunches VTVL_Auto_Tool.exe.
    - In Python source mode: copies updated source files (src/, main.py, docs, tests/) directly.
    Returns path to the update helper script (or target_dir in source mode).
    """
    app_dir = (target_dir or get_app_base_dir()).resolve()

    if not is_frozen:
        # Source mode: safe in-place copy of code/docs while skipping user data & venv
        for item in payload_root.iterdir():
            if item.name in PRESERVED_NAMES or item.name.startswith("."):
                continue
            dest = app_dir / item.name
            if item.is_dir():
                if dest.exists():
                    shutil.rmtree(dest, ignore_errors=True)
                shutil.copytree(item, dest)
            else:
                shutil.copy2(item, dest)
        return app_dir

    # Frozen .exe mode: generate batch updater that waits for current exe to exit, copies files, relaunches
    pid = os.getpid()
    stage_root = payload_root.parent.parent
    bat_path = stage_root / "apply_vtvl_update.bat"
    exe_path = app_dir / "VTVL_Auto_Tool.exe"

    # Use robocopy with /XD (exclude dirs) and /XF (exclude files) so user data is 100% untouched!
    bat_content = (
        "@echo off\r\n"
        "chcp 65001 >nul\r\n"
        "echo Dang cap nhat VTVL Auto Tool, vui long cho trong giay lat...\r\n"
        f"set PID={pid}\r\n"
        "set /a COUNT=0\r\n"
        ":WAIT_LOOP\r\n"
        'tasklist /FI "PID eq %PID%" 2>nul | find "%PID%" >nul\r\n'
        "if not errorlevel 1 (\r\n"
        "  set /a COUNT+=1\r\n"
        "  if %COUNT% GEQ 25 goto DO_COPY\r\n"
        "  ping 127.0.0.1 -n 2 >nul\r\n"
        "  goto WAIT_LOOP\r\n"
        ")\r\n"
        ":DO_COPY\r\n"
        f'robocopy "{payload_root}" "{app_dir}" /E /IS /IT /R:5 /W:1 /XD DU_LIEU BAO_CAO .chrome-debug-profile .venv .git /XF config.json selectors_override.json >nul\r\n'
        "if %ERRORLEVEL% GEQ 8 (\r\n"
        "  echo Cap nhat that bai! Vui long dong het cua so VTVL_Auto_Tool.exe va thu lai.\r\n"
        "  pause\r\n"
        "  exit /b 1\r\n"
        ")\r\n"
        "echo Cap nhat thanh cong! Dang mo lai VTVL Auto Tool...\r\n"
        f'start "" "{exe_path}"\r\n'
        "exit /b 0\r\n"
    )
    bat_path.write_text(bat_content, encoding="utf-8")

    subprocess.Popen(
        ["cmd.exe", "/c", str(bat_path)],
        creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
        close_fds=True,
    )
    return bat_path
