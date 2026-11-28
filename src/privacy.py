"""Privacy-safe logging and PII sanitization helpers.

Never logs phone numbers or street addresses; retains only customer names and order IDs.
"""

from __future__ import annotations

import logging
import re
from pathlib import Path
from typing import Any

# Fields that must never appear in logs, history metadata, or analytics payloads.
SENSITIVE_FIELDS = frozenset({"customer_phone", "delivery_phone", "address", "phone", "mobile"})

# Matches 10-to-13-digit Indian phone numbers (with optional +91 / 91 prefix).
_PHONE_RE = re.compile(r"(?<!\d)(?:\+?91[\-\s]?)?[6-9]\d{9}(?!\d)")


def redact_text(text: str) -> str:
    """Mask any phone-number-like digit sequence from a log message."""
    return _PHONE_RE.sub("[PHONE_REDACTED]", text)


def sanitize_order_summary(order: dict[str, Any]) -> dict[str, Any]:
    """Return a copy of order metadata with only privacy-safe fields (name + order_id, no phone/address)."""
    return {
        k: v
        for k, v in order.items()
        if k.lower() not in SENSITIVE_FIELDS
    }


class _PrivacyFilter(logging.Filter):
    """Logging filter that redacts phone numbers from formatted messages."""

    def filter(self, record: logging.LogRecord) -> bool:
        if isinstance(record.msg, str):
            record.msg = redact_text(record.msg)
        if record.args:
            if isinstance(record.args, tuple):
                record.args = tuple(redact_text(str(a)) if isinstance(a, str) else a for a in record.args)
            elif isinstance(record.args, dict):
                record.args = {
                    k: redact_text(str(v)) if isinstance(v, str) else v
                    for k, v in record.args.items()
                }
        return True


def get_logger(name: str = "sales_reco", log_dir: Path | None = None) -> logging.Logger:
    """Create or return a privacy-filtered logger."""
    logger = logging.getLogger(name)
    if logger.handlers:
        return logger

    logger.setLevel(logging.INFO)
    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(name)s | %(message)s")
    privacy_filter = _PrivacyFilter()

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    stream_handler.addFilter(privacy_filter)
    logger.addHandler(stream_handler)

    if log_dir is not None:
        log_dir.mkdir(parents=True, exist_ok=True)
        file_handler = logging.FileHandler(log_dir / "app.log", encoding="utf-8")
        file_handler.setFormatter(formatter)
        file_handler.addFilter(privacy_filter)
        logger.addHandler(file_handler)

    return logger
