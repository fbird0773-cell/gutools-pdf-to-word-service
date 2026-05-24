"""Local Flask API for the PDF-to-Word MVP interface test.

P0-1E-9 only enables local test_client conversion against the existing core.
It does not expose a production service, call third-party APIs, or modify the
core converter.
"""

import os

try:
    from flask import Flask, Response, jsonify, request
    FLASK_AVAILABLE = True
except Exception:  # pragma: no cover - used when Flask is not installed
    Flask = None
    Response = None
    jsonify = None
    request = None
    FLASK_AVAILABLE = False

try:
    from .config import API_PATH, HEALTH_PATH
    from .core_adapter import convert_pdf_to_docx
    from .errors import (
        CONVERT_FAILED,
        ENCRYPTED_OR_PROTECTED,
        INVALID_FILE_TYPE,
        INTERNAL_ERROR,
        PAGE_LIMIT_EXCEEDED,
        SCANNED_PDF_UNSUPPORTED,
        error_response,
    )
    from .filename_utils import build_output_filename
    from .temp_manager import cleanup_task_dir, create_task_dir
    from .validation import validate_upload_meta
except ImportError:  # pragma: no cover - supports direct script imports
    from config import API_PATH, HEALTH_PATH
    from core_adapter import convert_pdf_to_docx
    from errors import (
        CONVERT_FAILED,
        ENCRYPTED_OR_PROTECTED,
        INVALID_FILE_TYPE,
        INTERNAL_ERROR,
        PAGE_LIMIT_EXCEEDED,
        SCANNED_PDF_UNSUPPORTED,
        error_response,
    )
    from filename_utils import build_output_filename
    from temp_manager import cleanup_task_dir, create_task_dir
    from validation import validate_upload_meta


DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
LOCAL_FRONTEND_ORIGIN = "http://127.0.0.1:8765"


def _json_error(error_code, message, status_code=400):
    payload = error_response(error_code, message, status_code=status_code)
    status = payload.pop("status_code", status_code)
    return jsonify(payload), status


def _uploaded_file_size(file_storage):
    stream = file_storage.stream
    try:
        current = stream.tell()
    except Exception:
        current = 0
    try:
        stream.seek(0, os.SEEK_END)
        size = stream.tell()
        stream.seek(0)
    except Exception:
        size = 0
        try:
            stream.seek(current)
        except Exception:
            pass
    return size


def _percent_encode_utf8(value):
    safe = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789!#$&+-.^_`|~"
    parts = []
    for byte in value.encode("utf-8"):
        if byte in safe:
            parts.append(chr(byte))
        else:
            parts.append(f"%{byte:02X}")
    return "".join(parts)


def _content_disposition(filename):
    encoded = _percent_encode_utf8(filename)
    return f"attachment; filename=\"gutools_pdf_to_word.docx\"; filename*=UTF-8''{encoded}"


def _map_conversion_error(exc):
    message = str(exc) or "转换失败，可能是文件结构较复杂或格式异常。"
    lowered = message.lower()
    if "加密" in message or "受保护" in message or "encrypted" in lowered:
        return ENCRYPTED_OR_PROTECTED, "当前不支持加密或受保护 PDF，请使用未加密的 PDF 文件。", 400
    if "页数" in message or "page" in lowered:
        return PAGE_LIMIT_EXCEEDED, "文件页数超过当前免费基础版限制，请拆分后再转换。", 400
    if "ocr" in lowered or "扫描" in message or "图片型" in message:
        return SCANNED_PDF_UNSUPPORTED, "当前免费基础版不做 OCR，扫描件或图片型 PDF 可能无法识别文字。", 400
    return CONVERT_FAILED, "转换失败，可能是文件结构较复杂或格式异常。可以换一个 PDF 试试。", 500


def create_app():
    """Create the local Flask app when Flask is available."""
    if not FLASK_AVAILABLE:
        return None

    app = Flask(__name__)

    @app.after_request
    def add_local_cors_headers(response):
        origin = request.headers.get("Origin")
        if origin == LOCAL_FRONTEND_ORIGIN:
            response.headers["Access-Control-Allow-Origin"] = LOCAL_FRONTEND_ORIGIN
            response.headers["Access-Control-Allow-Methods"] = "POST, OPTIONS"
            response.headers["Access-Control-Allow-Headers"] = "Content-Type"
            response.headers["Access-Control-Expose-Headers"] = "Content-Disposition, Content-Type"
        return response

    @app.get(HEALTH_PATH)
    def health():
        return jsonify({"ok": True, "service": "pdf-to-word", "status": "local-interface-test"})

    @app.route(API_PATH, methods=["POST", "OPTIONS"])
    def convert():
        if request.method == "OPTIONS":
            return ("", 204)

        uploaded = request.files.get("file")
        if uploaded is None or not uploaded.filename:
            return _json_error(INVALID_FILE_TYPE, "请上传 PDF 文件。", status_code=400)

        file_size = _uploaded_file_size(uploaded)
        validation = validate_upload_meta(uploaded.filename, file_size)
        if not validation["ok"]:
            return _json_error(validation["error_code"], validation["message"], status_code=400)

        task_dir = None
        try:
            task_dir = create_task_dir()
            input_pdf = task_dir / "input.pdf"
            output_docx = task_dir / "output.docx"
            uploaded.save(str(input_pdf))

            convert_pdf_to_docx(input_pdf, output_docx)
            if not output_docx.exists() or output_docx.stat().st_size <= 0:
                return _json_error(CONVERT_FAILED, "转换失败，未生成有效 Word 文件。", status_code=500)

            docx_bytes = output_docx.read_bytes()
            output_filename = build_output_filename(uploaded.filename)
            response = Response(docx_bytes, mimetype=DOCX_MIME)
            response.headers["Content-Disposition"] = _content_disposition(output_filename)
            return response
        except Exception as exc:
            error_code, message, status_code = _map_conversion_error(exc)
            if status_code >= 500 and error_code == CONVERT_FAILED and not str(exc):
                error_code = INTERNAL_ERROR
            return _json_error(error_code, message, status_code=status_code)
        finally:
            if task_dir is not None:
                cleanup_task_dir(task_dir)

    return app


app = create_app()


if __name__ == "__main__":
    if app is None:
        print("WARN: FLASK_NOT_INSTALLED_LOCAL_BACKEND_SKELETON_ONLY")
    else:
        print("PDF-to-Word local API running at http://127.0.0.1:5005")
        app.run(host="127.0.0.1", port=5005, debug=False)
