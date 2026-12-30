"""Logging setup writing to BAO_CAO/nhat_ky_chay.log and streaming to GUI."""
import logging
from pathlib import Path
from typing import Callable, Optional


class CallbackLogHandler(logging.Handler):
    def __init__(self, callback: Callable[[str, str], None]):
        super().__init__()
        self._callback = callback

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = self.format(record)
            self._callback(record.levelname, msg)
        except Exception:
            pass


def setup_logger(
    log_file: Path,
    gui_callback: Optional[Callable[[str, str], None]] = None,
) -> logging.Logger:
    log_file.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("vtvl_auto")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()
    logger.propagate = False

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(log_file, mode="a", encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    ch = logging.StreamHandler()
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    if gui_callback is not None:
        gh = CallbackLogHandler(gui_callback)
        gh.setLevel(logging.INFO)
        gh.setFormatter(fmt)
        logger.addHandler(gh)

    return logger
