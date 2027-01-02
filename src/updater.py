"""Self-updater powered by GitHub Releases (safe, never overwrites while running, auto-restarts new version)."""
import json
import os
import re
import shutil
import ssl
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


def _build_ssl_context() -> ssl.SSLContext:
    """Build a strictly verified SSLContext that trusts BOTH:
      1. Bundled Mozilla CA store (`certifi.where()`, packaged inside the frozen .exe), AND
      2. Windows system Root & Intermediate CA stores (corporate proxy / AV CAs via `ssl.enum_certificates`).
    Never disables TLS verification!
    """
    cafile: Optional[str] = None
    try:
        import certifi  # type: ignore

        cand = certifi.where()
        if cand and Path(cand).is_file():
            cafile = cand
    except Exception:
        cafile = None

    ctx = ssl.create_default_context(cafile=cafile) if cafile else ssl.create_default_context()

    # Merge Windows OS Root & CA stores (essential behind agency/corporate HTTPS proxies or AV SSL inspection)
    if sys.platform == "win32" and hasattr(ssl, "enum_certificates"):
        for store_name in ("ROOT", "CA"):
            try:
                for cert_bytes, encoding, trust in ssl.enum_certificates(store_name):
                    if encoding != "x509_asn":
                        continue
                    # Include certs trusted for server auth (or unrestricted True)
                    if trust is True or (isinstance(trust, set) and "1.3.6.1.5.5.7.3.1" in trust):
                        try:
                            ctx.load_verify_locations(cadata=ssl.DER_cert_to_PEM_cert(cert_bytes))
                        except Exception:
                            continue
            except Exception:
                continue
    return ctx


def _is_ssl_verify_error(exc: BaseException) -> bool:
    """Return True if exception chain contains an SSL certificate verification error."""
    cur: Optional[BaseException] = exc
    seen: set[int] = set()
    while cur is not None and id(cur) not in seen:
        seen.add(id(cur))
        if isinstance(cur, ssl.SSLError):
            return True
        if isinstance(cur, urllib.error.URLError) and isinstance(cur.reason, ssl.SSLError):
            return True
        msg = str(cur).upper()
        if "CERTIFICATE_VERIFY_FAILED" in msg or "SSL" in msg and "CERTIFICATE" in msg:
            return True
        cur = cur.__cause__ or cur.__context__
    return False


def _winhttp_fetch_text(url: str, headers: dict, timeout_sec: int = 20) -> str:
    """Verified Windows native TLS (Schannel / WinHTTP) fallback via PowerShell Invoke-RestMethod/WebRequest.
    Uses the exact same OS TLS/proxy/CA stack as Microsoft Edge & Chrome (strict certificate verification ON).
    """
    hdr_pairs = "; ".join(
        f"'{k.replace(chr(39), chr(39)*2)}'='{str(v).replace(chr(39), chr(39)*2)}'"
        for k, v in headers.items()
    )
    safe_url = url.replace("'", "''")
    ps_script = (
        "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; "
        "$ProgressPreference = 'SilentlyContinue'; "
        f"$r = Invoke-WebRequest -Uri '{safe_url}' -Headers @{{{hdr_pairs}}} -TimeoutSec {int(timeout_sec)} -UseBasicParsing; "
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
        "[Console]::Write($r.Content)"
    )
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    res = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=max(10, int(timeout_sec) + 15),
        creationflags=creationflags,
        check=False,
    )
    if res.returncode != 0:
        err = res.stderr.decode("utf-8", errors="ignore").strip()
        raise RuntimeError(err or f"PowerShell TLS exit code {res.returncode}")
    return res.stdout.decode("utf-8", errors="strict")


def _winhttp_download_file(url: str, dest_path: Path, headers: dict, timeout_sec: int = 180) -> None:
    """Verified Windows native TLS (Schannel / WinHTTP) file download fallback."""
    hdr_pairs = "; ".join(
        f"'{k.replace(chr(39), chr(39)*2)}'='{str(v).replace(chr(39), chr(39)*2)}'"
        for k, v in headers.items()
    )
    safe_url = url.replace("'", "''")
    safe_dest = str(dest_path.resolve()).replace("'", "''")
    ps_script = (
        "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; "
        "$ProgressPreference = 'SilentlyContinue'; "
        f"Invoke-WebRequest -Uri '{safe_url}' -OutFile '{safe_dest}' -Headers @{{{hdr_pairs}}} -TimeoutSec {int(timeout_sec)} -UseBasicParsing"
    )
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    res = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=max(30, int(timeout_sec) + 30),
        creationflags=creationflags,
        check=False,
    )
    if res.returncode != 0 or not dest_path.exists():
        err = res.stderr.decode("utf-8", errors="ignore").strip()
        raise RuntimeError(err or f"PowerShell download exit code {res.returncode}")

# Folders/files NEVER overwritten when applying an update
PRESERVED_NAMES = {
    "DU_LIEU",
    "DU_LIEU_GHEP",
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
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": USER_AGENT,
    }
    req = urllib.request.Request(api_url, headers=headers)
    try:
        ssl_ctx = _build_ssl_context()
        with urllib.request.urlopen(req, timeout=timeout_sec, context=ssl_ctx) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            raise RuntimeError(
                f"Chưa có bản phát hành (Release) nào trên GitHub ({GITHUB_REPO})."
            ) from exc
        raise RuntimeError(f"Không kết nối được GitHub (HTTP {exc.code}): {exc.reason}") from exc
    except Exception as exc:
        if sys.platform == "win32" and _is_ssl_verify_error(exc):
            try:
                raw_text = _winhttp_fetch_text(api_url, headers=headers, timeout_sec=timeout_sec)
                data = json.loads(raw_text)
            except Exception as win_exc:
                raise RuntimeError(
                    f"Không kiểm tra được bản cập nhật từ GitHub (lỗi SSL/TLS): {exc} | WinHTTP: {win_exc}"
                ) from win_exc
        else:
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
    headers = {"User-Agent": USER_AGENT}
    req = urllib.request.Request(url, headers=headers)
    tmp_dest = dest_path.with_suffix(dest_path.suffix + ".part")
    try:
        ssl_ctx = _build_ssl_context()
        with urllib.request.urlopen(req, timeout=timeout_sec, context=ssl_ctx) as resp:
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
    except Exception as exc:
        if sys.platform == "win32" and _is_ssl_verify_error(exc):
            _winhttp_download_file(url, tmp_dest, headers=headers, timeout_sec=timeout_sec)
            if progress_cb:
                try:
                    sz = tmp_dest.stat().st_size
                    progress_cb(sz, sz)
                except Exception:
                    pass
        else:
            raise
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
    NEVER modifies any file in the live application directory.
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


def apply_source_update_directory(payload_root: Path, target_dir: Path) -> Path:
    """Copy updated files from `payload_root` into `target_dir` while strictly preserving user data & config."""
    app_dir = target_dir.resolve()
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


def _resolve_relaunch_command(app_dir: Path, is_frozen: bool) -> Tuple[Path, str]:
    """Return (executable_path, optional_args) to relaunch the updated application cleanly."""
    if is_frozen:
        return app_dir / "VTVL_Auto_Tool.exe", ""
    py_exe = Path(sys.executable).resolve()
    pyw_cand = py_exe.with_name("pythonw.exe")
    if pyw_cand.exists():
        py_exe = pyw_cand
    return py_exe, f'"{app_dir / "main.py"}"'


def build_windows_updater_script(
    payload_root: Path,
    app_dir: Path,
    pid: int,
    is_frozen: bool,
    relaunch_exe: Optional[Path] = None,
    relaunch_args: Optional[str] = None,
    cleanup_dir: Optional[Path] = None,
) -> str:
    """Build a detached Windows batch updater that:
      1. Waits until the exact old PID has completely exited (exact CSV match — zero false positives).
      2. ABORTS cleanly if the old app is still running after timeout (NEVER overwrites a running app!).
      3. Applies updated files while preserving DU_LIEU, BAO_CAO, config.json, .chrome-debug-profile, .venv.
      4. Automatically launches the new version with working directory set to app_dir.
    """
    app_dir = app_dir.resolve()
    payload_root = payload_root.resolve()
    if relaunch_exe is None or relaunch_args is None:
        default_exe, default_args = _resolve_relaunch_command(app_dir, is_frozen)
        relaunch_exe = relaunch_exe or default_exe
        relaunch_args = default_args if relaunch_args is None else relaunch_args

    lines = [
        "@echo off",
        "title Dang cap nhat VTVL Auto Tool...",
        "chcp 65001 >nul",
        "echo =============================================================",
        "echo   VTVL AUTO TOOL — TU DONG CAP NHAT PHIEN BAN MOI",
        "echo =============================================================",
        "echo [1/3] Dang cho phan mem cu dong hoan toan (khong ghi de khi dang chay)...",
        f"set PID={int(pid)}",
        "set /a COUNT=0",
        ":WAIT_LOOP",
        'tasklist /FI "PID eq %PID%" /FO CSV /NH 2>nul | findstr /C:",\\"%PID%\\"," >nul',
        "if not errorlevel 1 (",
        "  set /a COUNT+=1",
        "  if %COUNT% GEQ 45 goto ABORT_STILL_RUNNING",
        "  ping 127.0.0.1 -n 2 >nul",
        "  goto WAIT_LOOP",
        ")",
        "rem Cho them 1 giay de Windows giai phong hoan toan tep DLL/EXE",
        "ping 127.0.0.1 -n 2 >nul",
        "echo [2/3] Dang cai dat phien ban moi (giu nguyen DU_LIEU, BAO_CAO, config.json)...",
    ]

    if is_frozen:
        # Avoid parenthesized `if (...)` around paths so folder names containing ')' (e.g. 'VTVL (1)') NEVER break cmd.exe!
        lines.extend([
            f'if not exist "{payload_root / "_internal"}" goto SKIP_INTERNAL',
            f'robocopy "{payload_root / "_internal"}" "{app_dir / "_internal"}" /MIR /R:5 /W:1 /NFL /NDL /NJH /NJS /NC /NS >nul',
            "if errorlevel 8 goto COPY_FAILED",
            ":SKIP_INTERNAL",
            f'robocopy "{payload_root}" "{app_dir}" /E /IS /IT /R:5 /W:1 /NFL /NDL /NJH /NJS /NC /NS '
            "/XD DU_LIEU DU_LIEU_GHEP BAO_CAO .chrome-debug-profile .venv .git _internal "
            "/XF config.json selectors_override.json >nul",
            "if errorlevel 8 goto COPY_FAILED",
        ])
    else:
        lines.extend([
            f'robocopy "{payload_root}" "{app_dir}" /E /IS /IT /R:5 /W:1 /NFL /NDL /NJH /NJS /NC /NS '
            "/XD DU_LIEU DU_LIEU_GHEP BAO_CAO .chrome-debug-profile .venv .git __pycache__ "
            "/XF config.json selectors_override.json >nul",
            "if errorlevel 8 goto COPY_FAILED",
        ])

    if cleanup_dir is not None:
        lines.append(f'rmdir /S /Q "{cleanup_dir.resolve()}" >nul 2>nul')
        lines.append(f'del /F /Q "{cleanup_dir.resolve().parent / "*.zip"}" >nul 2>nul')

    launch_line = (
        f'start "" /D "{app_dir}" "{relaunch_exe}" {relaunch_args}'.rstrip()
        if relaunch_args
        else f'start "" /D "{app_dir}" "{relaunch_exe}"'
    )
    lines.extend([
        "echo [3/3] Cap nhat thanh cong! Dang tu dong mo lai VTVL Auto Tool...",
        f'cd /d "{app_dir}"',
        launch_line,
        "ping 127.0.0.1 -n 2 >nul",
        "exit /b 0",
        "",
        ":ABORT_STILL_RUNNING",
        "echo.",
        "echo [HUY CAP NHAT] Phan mem cu van dang chay nen da huy ghi de de bao ve du lieu!",
        "echo Vui long dong het cua so VTVL Auto Tool roi chay lai thao tac cap nhat.",
        "pause",
        "exit /b 2",
        "",
        ":COPY_FAILED",
        "echo.",
        "echo [LOI CAP NHAT] Khong the ghi tep phien ban moi (co the tep dang bi khoa).",
        "echo Vui long dong het cua so VTVL Auto Tool va thu lai.",
        "pause",
        "exit /b 1",
        "",
    ])
    return "\r\n".join(lines)


def launch_self_update_and_exit_script(
    payload_root: Path,
    is_frozen: bool,
    target_dir: Optional[Path] = None,
    spawn_updater: bool = True,
) -> Path:
    """Spawn a detached Windows updater script that waits for the current app process to exit
    completely BEFORE overwriting files (never updates while running), then automatically
    relaunches the updated application (both frozen .exe and Python source modes).

    Returns the path to the generated updater script.
    """
    app_dir = (target_dir or get_app_base_dir()).resolve()
    payload_root = payload_root.resolve()
    pid = os.getpid()

    # Place the .bat script in %TEMP%/vtvl_auto_update so it is never inside app_dir or payload_root
    stage_parent = Path(tempfile.gettempdir()) / "vtvl_auto_update"
    stage_parent.mkdir(parents=True, exist_ok=True)
    bat_path = stage_parent / "apply_vtvl_update.bat"

    cleanup_dir: Optional[Path] = None
    try:
        if stage_parent.resolve() in payload_root.parents:
            cleanup_dir = stage_parent / "extracted"
    except Exception:
        cleanup_dir = None

    bat_content = build_windows_updater_script(
        payload_root=payload_root,
        app_dir=app_dir,
        pid=pid,
        is_frozen=is_frozen,
        cleanup_dir=cleanup_dir,
    )
    bat_path.write_text(bat_content, encoding="utf-8")

    if spawn_updater:
        subprocess.Popen(
            ["cmd.exe", "/c", str(bat_path)],
            creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
            close_fds=True,
        )
    return bat_path
