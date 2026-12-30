"""Logging setup with thread-safe dynamic secret masking and GUI callback streaming."""
import logging
import threading
from pathlib import Path
from typing import Callable, Iterable, Optional

REDACTED = "***REDACTED***"


def mask_password_summary(password: Optional[str]) -> str:
    """Return a non-sensitive summary string such as '<SET len=12>'."""
    if not password:
        return "<EMPTY>"
    return f"<SET len={len(password)}>"


class SecretMaskingFilter(logging.Filter):
    """Masks registered secret strings (passwords, tokens) in all log records."""

    def __init__(self, min_length: int = 3):
        super().__init__()
        self._min_length = min_length
        self._lock = threading.RLock()
        self._secrets: set[str] = set()

    def register_secret(self, secret: Optional[str]) -> None:
        if not secret:
            return
        value = str(secret)
        if len(value) < self._min_length:
            return
        with self._lock:
            self._secrets.add(value)

    def register_secrets(self, secrets: Iterable[Optional[str]]) -> None:
        for secret in secrets:
            self.register_secret(secret)

    def clear(self) -> None:
        with self._lock:
            self._secrets.clear()

    def mask_text(self, text: str) -> str:
        if not text:
            return text
        with self._lock:
            if not self._secrets:
                return text
            ordered = sorted(self._secrets, key=len, reverse=True)
        masked = text
        for secret in ordered:
            if secret in masked:
                masked = masked.replace(secret, REDACTED)
        return masked

    def _mask_value(self, value: object) -> object:
        if isinstance(value, str):
            return self.mask_text(value)
        if isinstance(value, dict):
            return {k: self._mask_value(v) for k, v in value.items()}
        if isinstance(value, tuple):
            return tuple(self._mask_value(v) for v in value)
        if isinstance(value, list):
            return [self._mask_value(v) for v in value]
        return value

    def filter(self, record: logging.LogRecord) -> bool:
        if isinstance(record.msg, str):
            record.msg = self.mask_text(record.msg)
        if record.args:
            record.args = self._mask_value(record.args)
        return True


class MaskingFormatter(logging.Formatter):
    """Formatter guaranteeing rendered output (including tracebacks) is masked."""

    def __init__(
        self,
        fmt: str,
        secret_filter: SecretMaskingFilter,
        datefmt: Optional[str] = None,
    ):
        super().__init__(fmt=fmt, datefmt=datefmt)
        self._secret_filter = secret_filter

    def format(self, record: logging.LogRecord) -> str:
        return self._secret_filter.mask_text(super().format(record))

    def formatException(self, ei) -> str:  # type: ignore[override]
        return self._secret_filter.mask_text(super().formatException(ei))


_GLOBAL_SECRET_MASKER = SecretMaskingFilter()


def get_secret_masker() -> SecretMaskingFilter:
    """Return the process-wide secret masker shared across all loggers and drivers."""
    return _GLOBAL_SECRET_MASKER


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
    secret_masker: Optional[SecretMaskingFilter] = None,
) -> logging.Logger:
    log_file.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("vtvl_auto")
    logger.setLevel(logging.DEBUG)
    for existing in list(logger.handlers):
        logger.removeHandler(existing)
        try:
            existing.close()
        except Exception:
            pass
    logger.propagate = False

    masker = secret_masker or _GLOBAL_SECRET_MASKER
    fmt = MaskingFormatter(
        "%(asctime)s [%(levelname)s] %(message)s",
        secret_filter=masker,
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(log_file, mode="a", encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)
    fh.addFilter(masker)
    logger.addHandler(fh)

    ch = logging.StreamHandler()
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)
    ch.addFilter(masker)
    logger.addHandler(ch)

    if gui_callback is not None:
        gh = CallbackLogHandler(gui_callback)
        gh.setLevel(logging.INFO)
        gh.setFormatter(fmt)
        gh.addFilter(masker)
        logger.addHandler(gh)

    return logger
