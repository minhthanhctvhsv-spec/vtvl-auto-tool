"""Password candidate generation, 5-password reuse detection, and lockout-safe error guards."""
from __future__ import annotations

import re
import unicodedata
from typing import Iterable, Tuple


def _normalize_text(text: str) -> str:
    nfc = unicodedata.normalize("NFC", str(text or ""))
    collapsed = re.sub(r"\s+", " ", nfc).strip().casefold()
    return collapsed.rstrip(".!?,;:")


NON_CREDENTIAL_LOGIN_ERROR_TOKENS: Tuple[str, ...] = (
    "timeout",
    "mất kết nối",
    "network error",
    "failed to fetch",
    "tạm khóa",
    "khóa tạm",
    "bị khóa",
    "temporarily disabled",
    "account is disabled",
    "account temporarily disabled",
)


def is_non_credential_login_error(error_message: str) -> bool:
    """Return True if login failed due to lockout or network/timeout (MUST NOT fallback-retry!)."""
    norm = _normalize_text(error_message)
    if not norm:
        return False
    return any(tok in norm for tok in NON_CREDENTIAL_LOGIN_ERROR_TOKENS)


class PasswordStrategy:
    """Generates candidate passwords and strictly decides whether to rotate suffix."""

    DEFAULT_SUFFIXES: Tuple[str, ...] = ("", "!", "&", "$", "#")
    DEFAULT_REUSE_PATTERNS: Tuple[str, ...] = (
        "Mật khẩu mới không được trùng 5 mật khẩu gần nhất",
        "trùng 5 mật khẩu gần nhất",
        "5 mật khẩu gần nhất",
        "không được trùng với mật khẩu cũ",
        "password was used recently",
        "previously used",
    )
    DEFAULT_STOP_PATTERNS: Tuple[str, ...] = (
        "mật khẩu hiện tại không đúng",
        "mật khẩu cũ không đúng",
        "sai mật khẩu hiện tại",
        "tạm khóa",
        "khóa tạm",
        "bị khóa",
        "temporarily disabled",
        "account is disabled",
        "timeout",
        "mất kết nối",
        "network error",
        "failed to fetch",
    )

    def __init__(
        self,
        suffixes: Iterable[str] | None = None,
        reuse_error_patterns: Iterable[str] | None = None,
        stop_immediately_error_patterns: Iterable[str] | None = None,
    ):
        raw_suffixes = tuple(str(s) for s in (suffixes if suffixes is not None else self.DEFAULT_SUFFIXES))
        if not raw_suffixes:
            raise ValueError("Danh sách hậu tố mật khẩu không được rỗng.")
        self.suffixes = raw_suffixes

        raw_reuse = reuse_error_patterns if reuse_error_patterns is not None else self.DEFAULT_REUSE_PATTERNS
        raw_stop = (
            stop_immediately_error_patterns
            if stop_immediately_error_patterns is not None
            else self.DEFAULT_STOP_PATTERNS
        )
        self._reuse_patterns = tuple(_normalize_text(p) for p in raw_reuse if str(p).strip())
        self._stop_patterns = tuple(_normalize_text(p) for p in raw_stop if str(p).strip())

    def generate_candidates(self, base_password: str) -> list[str]:
        if not base_password or not str(base_password).strip():
            raise ValueError("Mật khẩu mới mục tiêu (cột Mật khẩu mới) không được để trống.")
        base = str(base_password)
        seen: set[str] = set()
        out: list[str] = []
        for sfx in self.suffixes:
            cand = f"{base}{sfx}"
            if cand not in seen:
                seen.add(cand)
                out.append(cand)
        return out

    def is_reuse_history_error(self, error_message: str) -> bool:
        norm = _normalize_text(error_message)
        if not norm:
            return False
        return any(pat in norm for pat in self._reuse_patterns)

    def should_retry_next_suffix(self, error_message: str) -> bool:
        norm = _normalize_text(error_message)
        if not norm:
            return False
        if any(stop in norm for stop in self._stop_patterns):
            return False
        return self.is_reuse_history_error(error_message)
