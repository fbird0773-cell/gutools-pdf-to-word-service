"""Temporary directory management for PDF-to-Word conversions."""

from __future__ import annotations

import shutil
import tempfile
import uuid
from pathlib import Path


RUNTIME_ROOT_NAME = "gutools_pdf_to_word_runtime"
TASK_PREFIX = "task_"


def runtime_root() -> Path:
    """Return an external runtime directory under the system temp folder."""
    root = Path(tempfile.gettempdir()) / RUNTIME_ROOT_NAME
    root.mkdir(parents=True, exist_ok=True)
    return root


def create_task_dir() -> Path:
    """Create a per-conversion task directory outside the source tree."""
    task_dir = runtime_root() / f"{TASK_PREFIX}{uuid.uuid4().hex}"
    task_dir.mkdir(parents=True, exist_ok=False)
    return task_dir


def cleanup_task_dir(task_dir) -> None:
    """Remove a per-conversion task directory if it exists."""
    if task_dir is None:
        return
    path = Path(task_dir)
    if path.exists():
        shutil.rmtree(path, ignore_errors=True)