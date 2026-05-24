"""Configuration constants for the PDF-to-Word local backend skeleton."""

MAX_UPLOAD_MB = 20
MAX_PAGES = 80
TIMEOUT_SECONDS = 120
API_PATH = "/api/tools/pdf/pdf-to-word/convert"
HEALTH_PATH = "/api/tools/pdf/pdf-to-word/health"
ALLOWED_EXTENSIONS = {".pdf"}
OUTPUT_SUFFIX = "_Gutools_PDF转Word.docx"

