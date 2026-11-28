"""Decode HeyHomie POS ULID order IDs into IST timestamps.

POS orders have IDs formatted as ``order_<26-char ULID>``.
The first 10 characters after ``order_`` encode a 48-bit millisecond timestamp
since Unix epoch (UTC) in Crockford Base32. Adding +05:30 yields IST.
"""

from __future__ import annotations

from datetime import datetime, timedelta, timezone

CROCKFORD_ALPHABET = "0123456789ABCDEFGHJKMNPQRSTVWXYZ"
_CROCKFORD_MAP: dict[str, int] = {ch: idx for idx, ch in enumerate(CROCKFORD_ALPHABET)}
# Standard Crockford Base32 decode aliases
_CROCKFORD_MAP["I"] = 1
_CROCKFORD_MAP["L"] = 1
_CROCKFORD_MAP["O"] = 0

IST_OFFSET = timedelta(hours=5, minutes=30)
IST = timezone(IST_OFFSET, name="IST")


def decode_ulid_timestamp_ms(order_id: str) -> int:
    """Decode the 10-character Crockford Base32 timestamp prefix of ``order_<ULID>`` to epoch ms."""
    if not order_id or not isinstance(order_id, str):
        raise ValueError("order_id is empty or invalid.")

    raw = order_id.strip()
    if raw.lower().startswith("order_"):
        ulid_part = raw[6:]
    else:
        ulid_part = raw

    if len(ulid_part) < 10:
        raise ValueError(f"order_id '{order_id}' does not contain a valid 10-char ULID timestamp.")

    ts_chars = ulid_part[:10].upper()
    ms = 0
    for ch in ts_chars:
        if ch not in _CROCKFORD_MAP:
            raise ValueError(
                f"Invalid Crockford Base32 character '{ch}' in order_id '{order_id}'."
            )
        ms = ms * 32 + _CROCKFORD_MAP[ch]
    return ms


def decode_order_id_to_utc(order_id: str) -> datetime:
    """Decode ``order_<ULID>`` to a timezone-aware UTC datetime."""
    ms = decode_ulid_timestamp_ms(order_id)
    return datetime.fromtimestamp(ms / 1000.0, tz=timezone.utc)


def decode_order_id_to_ist(order_id: str) -> datetime:
    """Decode ``order_<ULID>`` to a timezone-aware IST (UTC+05:30) datetime."""
    return decode_order_id_to_utc(order_id).astimezone(IST)
