"""Privacy helpers: masking and file fingerprints.

Everything here is pure local computation. This package contains no
network code at all (enforced by tests/test_privacy.py).
"""
from __future__ import annotations

import hashlib
import re
from pathlib import Path

_DIGITS = re.compile(r"\d[\d\s\-]{4,}\d")
_EMAIL = re.compile(r"([\w.+-])[\w.+-]*@([\w-]+\.[\w.-]+)")


def sha256_file(path: str | Path) -> str:
    """SHA-256 fingerprint of an input file, for audit trails.

    Lets a reviewer confirm exactly which file was reconciled without
    the report having to embed the file's contents.
    """
    h = hashlib.sha256()
    with Path(path).open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def mask_digits(text: str) -> str:
    """Mask account/card/phone-like digit runs, keep first 2 + last 2."""
    def repl(m: re.Match) -> str:
        raw = m.group(0)
        digits = re.sub(r"\D", "", raw)
        if len(digits) < 6:
            return raw
        return f"{digits[:2]}{'*' * (len(digits) - 4)}{digits[-2:]}"
    return _DIGITS.sub(repl, text or "")


def mask_name(text: str) -> str:
    """Mask a counterparty/person/company name: first char + **."""
    text = (text or "").strip()
    if not text:
        return ""
    text = _EMAIL.sub(r"\1***@\2", text)
    text = mask_digits(text)
    if "*" in text and len(text) <= 8:
        return text
    return text[0] + "**" if len(text) > 1 else "*"


def mask_summary(text: str) -> str:
    """Mask digit runs and emails inside a summary, keep the words."""
    text = _EMAIL.sub(r"\1***@\2", text or "")
    return mask_digits(text)


def mask_ref(text: str) -> str:
    """Mask a voucher/invoice/reference number, keep a short tail."""
    text = (text or "").strip()
    if len(text) <= 4:
        return "***" if text else ""
    return "***" + text[-4:]
