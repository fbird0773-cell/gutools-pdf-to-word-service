"""Adapter for calling the local PDF-to-Word core bundled in this service."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path


def _service_src_dir() -> Path:
    return Path(__file__).resolve().parent


def _core_file() -> Path:
    return _service_src_dir() / "pdf_to_word_core.py"


def _load_core_module():
    core_file = _core_file()
    if not core_file.exists():
        raise RuntimeError(f"PDF-to-Word core file not found: {core_file}")

    module_name = "_gutools_pdf_to_word_core_local"
    spec = importlib.util.spec_from_file_location(module_name, str(core_file))
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Unable to load PDF-to-Word core module: {core_file}")

    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


def convert_pdf_to_docx(input_pdf, output_docx) -> Path:
    """Call pdf_to_word(pdf_path, output_path) from the bundled core module."""
    input_path = Path(input_pdf)
    output_path = Path(output_docx)
    if not input_path.exists():
        raise RuntimeError(f"Input PDF not found: {input_path}")

    core = _load_core_module()
    converter = getattr(core, "pdf_to_word", None)
    if converter is None:
        raise RuntimeError("pdf_to_word function not found in bundled core module")

    result = converter(input_path, output_path)
    return Path(result)