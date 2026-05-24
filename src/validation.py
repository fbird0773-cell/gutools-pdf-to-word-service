"""Metadata-only upload validation for the PDF-to-Word local API."""

from pathlib import Path

try:
    from .config import ALLOWED_EXTENSIONS, MAX_UPLOAD_MB
    from .errors import FILE_TOO_LARGE, INVALID_FILE_TYPE
except ImportError:  # pragma: no cover - supports direct script imports
    from config import ALLOWED_EXTENSIONS, MAX_UPLOAD_MB
    from errors import FILE_TOO_LARGE, INVALID_FILE_TYPE


def is_pdf_filename(filename):
    """Return True only when the final filename extension is .pdf."""
    name = str(filename or "").replace("\\", "/").rsplit("/", 1)[-1].strip()
    return bool(name) and Path(name).suffix.lower() in ALLOWED_EXTENSIONS


def validate_upload_meta(filename, file_size_bytes):
    """Validate upload metadata without parsing PDF contents."""
    if not is_pdf_filename(filename):
        return {
            "ok": False,
            "error_code": INVALID_FILE_TYPE,
            "message": "请上传 PDF 文件。",
        }

    try:
        size = int(file_size_bytes)
    except (TypeError, ValueError):
        size = -1

    if size <= 0:
        return {
            "ok": False,
            "error_code": INVALID_FILE_TYPE,
            "message": "文件为空或无法读取文件大小。",
        }

    if size > MAX_UPLOAD_MB * 1024 * 1024:
        return {
            "ok": False,
            "error_code": FILE_TOO_LARGE,
            "message": "文件超过当前免费基础版大小限制，请换一个较小的 PDF 再试。",
        }

    return {"ok": True, "error_code": None, "message": ""}
