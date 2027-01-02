"""Unit tests for GitHub Releases self-updater (version compare, strict SSL 3-tier, wait-exit-relaunch script)."""
import json
import ssl
import urllib.error
from pathlib import Path
from unittest.mock import patch

from src.updater import (
    _build_ssl_context,
    _is_ssl_verify_error,
    apply_source_update_directory,
    build_windows_updater_script,
    check_latest_release,
    download_file_with_progress,
    is_newer_version,
    launch_self_update_and_exit_script,
    parse_version_tuple,
)


def test_version_parsing_and_comparison():
    assert parse_version_tuple("v1.1.0") == (1, 1, 0)
    assert parse_version_tuple("1.2.3") == (1, 2, 3)
    assert is_newer_version("v1.2.0", "1.1.0") is True
    assert is_newer_version("v1.1.1", "1.1.0") is True
    assert is_newer_version("v1.1.0", "1.1.0") is False
    assert is_newer_version("v1.0.9", "1.1.0") is False
    assert is_newer_version("v2.0", "1.9.9") is True


def test_source_mode_update_preserves_user_data_and_config(tmp_path: Path):
    app_dir = tmp_path / "app"
    payload = tmp_path / "payload"
    (app_dir / "DU_LIEU" / "DON_VI_001").mkdir(parents=True)
    (app_dir / "BAO_CAO").mkdir(parents=True)
    (app_dir / "src").mkdir(parents=True)

    # User data & config that MUST NOT be touched
    (app_dir / "DU_LIEU" / "DON_VI_001" / "thong_tin.txt").write_text("KEEP_USER_DATA", encoding="utf-8")
    (app_dir / "BAO_CAO" / "trang_thai.json").write_text('{"keep": true}', encoding="utf-8")
    (app_dir / "config.json").write_text('{"period_label": "CUSTOM"}', encoding="utf-8")
    (app_dir / "src" / "constants.py").write_text('APP_VERSION = "1.0.0"', encoding="utf-8")

    # New update payload (even if it contains DU_LIEU / config.json, those MUST be ignored!)
    (payload / "DU_LIEU").mkdir(parents=True)
    (payload / "BAO_CAO").mkdir(parents=True)
    (payload / "src").mkdir(parents=True)
    (payload / "config.json").write_text('{"period_label": "OVERWRITE_ATTEMPT"}', encoding="utf-8")
    (payload / "src" / "constants.py").write_text('APP_VERSION = "1.2.0"', encoding="utf-8")
    (payload / "main.py").write_text("# new main", encoding="utf-8")

    apply_source_update_directory(payload, target_dir=app_dir)

    assert (app_dir / "src" / "constants.py").read_text(encoding="utf-8") == 'APP_VERSION = "1.2.0"'
    assert (app_dir / "main.py").read_text(encoding="utf-8") == "# new main"
    assert (app_dir / "DU_LIEU" / "DON_VI_001" / "thong_tin.txt").read_text(encoding="utf-8") == "KEEP_USER_DATA"
    assert (app_dir / "BAO_CAO" / "trang_thai.json").read_text(encoding="utf-8") == '{"keep": true}'
    assert (app_dir / "config.json").read_text(encoding="utf-8") == '{"period_label": "CUSTOM"}'


def test_updater_script_waits_for_exit_aborts_if_running_and_relaunches_both_modes(tmp_path: Path):
    app_dir = tmp_path / "VTVL_Auto_Tool"
    payload = tmp_path / "payload"
    app_dir.mkdir()
    payload.mkdir()

    # Frozen .exe mode script
    bat_frozen = build_windows_updater_script(
        payload_root=payload,
        app_dir=app_dir,
        pid=43210,
        is_frozen=True,
    )
    assert "set PID=43210" in bat_frozen
    assert "ABORT_STILL_RUNNING" in bat_frozen
    assert "/FO CSV /NH" in bat_frozen
    assert "/XD DU_LIEU DU_LIEU_GHEP BAO_CAO .chrome-debug-profile .venv .git _internal" in bat_frozen
    assert "/XF config.json selectors_override.json" in bat_frozen
    assert f'start "" /D "{app_dir.resolve()}" "{(app_dir / "VTVL_Auto_Tool.exe").resolve()}"' in bat_frozen

    # Source mode script (NEVER overwrites in-place while running; waits for PID exit & relaunches main.py!)
    bat_path = launch_self_update_and_exit_script(
        payload_root=payload,
        is_frozen=False,
        target_dir=app_dir,
        spawn_updater=False,
    )
    assert bat_path.exists()
    bat_src = bat_path.read_text(encoding="utf-8")
    assert "ABORT_STILL_RUNNING" in bat_src
    assert "main.py" in bat_src
    assert "/XD DU_LIEU DU_LIEU_GHEP BAO_CAO .chrome-debug-profile .venv .git __pycache__" in bat_src


def test_ssl_context_strict_verification_and_winhttp_fallback(tmp_path: Path):
    """Permanent SSL fix tests (v2.4.0):
    1. _build_ssl_context MUST keep CERT_REQUIRED + check_hostname=True (NEVER disable SSL verification!).
    2. _is_ssl_verify_error accurately distinguishes TLS cert errors from non-SSL network errors.
    3. check_latest_release & download_file_with_progress seamlessly fall back to Windows WinHTTP/Schannel
       when OpenSSL raises CERTIFICATE_VERIFY_FAILED.
    """
    ctx = _build_ssl_context()
    assert ctx.verify_mode == ssl.CERT_REQUIRED
    assert ctx.check_hostname is True
    assert ctx.cert_store_stats().get("x509_ca", 0) > 50

    cert_err = urllib.error.URLError(
        ssl.SSLCertVerificationError(1, "[SSL: CERTIFICATE_VERIFY_FAILED] unable to get local issuer certificate")
    )
    assert _is_ssl_verify_error(cert_err) is True
    assert _is_ssl_verify_error(urllib.error.URLError(ConnectionRefusedError("refused"))) is False

    fake_payload = json.dumps({
        "tag_name": "v2.4.0",
        "name": "v2.4.0",
        "body": "SSL fixed",
        "html_url": "https://github.com/example/repo/releases/tag/v2.4.0",
        "zipball_url": "https://api.github.com/repos/example/repo/zipball/v2.4.0",
        "assets": [
            {
                "name": "VTVL_Auto_Tool_v2.4.0_Portable.zip",
                "browser_download_url": "https://github.com/example/repo/releases/download/v2.4.0/VTVL_Auto_Tool_v2.4.0_Portable.zip",
                "size": 123456,
            }
        ],
    })

    with patch("src.updater.urllib.request.urlopen", side_effect=cert_err), \
         patch("src.updater._winhttp_fetch_text", return_value=fake_payload) as mock_winhttp_txt:
        rel = check_latest_release()
        assert rel.tag_name == "v2.4.0"
        assert rel.portable_zip_size == 123456
        mock_winhttp_txt.assert_called_once()

    dest_file = tmp_path / "dl.zip"

    def _fake_winhttp_dl(_url: str, dest: Path, headers=None, timeout_sec: int = 300) -> int:
        dest.write_bytes(b"PK\x03\x04FAKEZIP")
        return 11

    with patch("src.updater.urllib.request.urlopen", side_effect=cert_err), \
         patch("src.updater._winhttp_download_file", side_effect=_fake_winhttp_dl) as mock_winhttp_dl:
        prog_calls = []
        download_file_with_progress(
            "https://github.com/example/dl.zip",
            dest_file,
            progress_cb=lambda d, t: prog_calls.append((d, t)),
        )
        assert dest_file.read_bytes() == b"PK\x03\x04FAKEZIP"
        assert prog_calls and prog_calls[-1] == (11, 11)
        mock_winhttp_dl.assert_called_once()
