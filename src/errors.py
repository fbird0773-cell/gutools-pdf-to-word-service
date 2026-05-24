"""Frozen error codes for the PDF-to-Word backend skeleton."""

INVALID_FILE_TYPE = "INVALID_FILE_TYPE"
FILE_TOO_LARGE = "FILE_TOO_LARGE"
PAGE_LIMIT_EXCEEDED = "PAGE_LIMIT_EXCEEDED"
ENCRYPTED_OR_PROTECTED = "ENCRYPTED_OR_PROTECTED"
SCANNED_PDF_UNSUPPORTED = "SCANNED_PDF_UNSUPPORTED"
CONVERT_TIMEOUT = "CONVERT_TIMEOUT"
CONVERT_FAILED = "CONVERT_FAILED"
SERVER_BUSY = "SERVER_BUSY"
INTERNAL_ERROR = "INTERNAL_ERROR"

ERROR_CODES = {
    INVALID_FILE_TYPE,
    FILE_TOO_LARGE,
    PAGE_LIMIT_EXCEEDED,
    ENCRYPTED_OR_PROTECTED,
    SCANNED_PDF_UNSUPPORTED,
    CONVERT_TIMEOUT,
    CONVERT_FAILED,
    SERVER_BUSY,
    INTERNAL_ERROR,
}


def error_response(error_code, message, status_code=400):
    """Return a framework-neutral error payload.

    The skeleton avoids a hard Flask dependency in utility modules. Flask routes
    can convert this payload to JSON and use the embedded status code.
    """
    return {
        "ok": False,
        "error_code": error_code,
        "message": message,
        "status_code": status_code,
    }

