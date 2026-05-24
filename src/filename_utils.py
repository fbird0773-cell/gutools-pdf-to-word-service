"""Filename helpers for the PDF-to-Word backend skeleton."""

from pathlib import Path
import re

try:
    from .config import OUTPUT_SUFFIX
except ImportError:  # pragma: no cover - supports direct script imports
    from config import OUTPUT_SUFFIX


_UNSAFE_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_WHITESPACE = re.compile(r"\s+")
_MAX_BASENAME_LENGTH = 120
_FALLBACK_NAME = "converted.pdf"


def sanitize_original_name(filename):
    """Return a safe basename without path traversal or unsafe characters."""
    raw_name = str(filename or "").replace("\\", "/").rsplit("/", 1)[-1]
    safe_name = _UNSAFE_CHARS.sub("_", raw_name)
    safe_name = _WHITESPACE.sub(" ", safe_name).strip(" .")

    if not safe_name:
        safe_name = _FALLBACK_NAME

    if len(safe_name) > _MAX_BASENAME_LENGTH:
        suffix = Path(safe_name).suffix
        stem = Path(safe_name).stem[: _MAX_BASENAME_LENGTH - len(suffix)]
        safe_name = f"{stem}{suffix}".strip(" .") or _FALLBACK_NAME

    return safe_name


def build_output_filename(filename):
    """Build a safe DOCX filename from the original upload filename."""
    safe_name = sanitize_original_name(filename)
    stem = Path(safe_name).stem.strip(" .") or "converted"
    return f"{stem}{OUTPUT_SUFFIX}"

