"""Persistent configuration loader/saver (portable across Windows machines & frozen .exe)."""
import json
import os
from pathlib import Path
from typing import Optional

from .constants import detect_default_desktop_exe, get_app_base_dir
from .models import RunConfig

DEFAULT_CONFIG_PATH = get_app_base_dir() / "config.json"


def load_config(path: Optional[Path] = None) -> RunConfig:
    base_dir = get_app_base_dir()
    cfg_path = path or (base_dir / "config.json")
    cfg = RunConfig()
    if cfg_path.exists():
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            cfg = RunConfig.from_dict(data)
        except Exception:
            cfg = RunConfig()

    # Auto-resolve empty or foreign-machine paths so the portable package works out-of-the-box on any PC
    if not cfg.data_root_dir or not Path(cfg.data_root_dir).exists():
        cfg.data_root_dir = str(base_dir / "DU_LIEU")
    if not cfg.excel_staging_dir or not Path(cfg.excel_staging_dir).parent.exists():
        cfg.excel_staging_dir = str(base_dir / "DU_LIEU_GHEP")
    if not cfg.report_root_dir or not Path(cfg.report_root_dir).parent.exists():
        cfg.report_root_dir = str(base_dir / "BAO_CAO")
    if not cfg.desktop_exe_path or not Path(cfg.desktop_exe_path).exists():
        cfg.desktop_exe_path = detect_default_desktop_exe()
    return cfg


def save_config(config: RunConfig, path: Optional[Path] = None) -> None:
    cfg_path = path or (get_app_base_dir() / "config.json")
    cfg_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = cfg_path.with_suffix(".json.tmp")
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(config.to_dict(), f, ensure_ascii=False, indent=2)
    os.replace(tmp_path, cfg_path)
