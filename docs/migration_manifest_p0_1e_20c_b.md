# Migration manifest P0-1E-20C-B

Boundary: selected PDF to Word service files only.

This file records the migration in a public-safe form. It intentionally uses
relative paths and excludes local machine paths.

Copied into this isolated service:

- core source -> src/pdf_to_word_core.py
- local API app -> src/app.py
- local API config -> src/config.py
- local API adapter -> src/core_adapter.py
- local API error helpers -> src/errors.py
- filename helper -> src/filename_utils.py
- temporary file helper -> src/temp_manager.py
- upload validation helper -> src/validation.py

Excluded from this public service package:

- Gutools website carrier pages
- unrelated commercial modules
- user files and generated outputs
- local virtual environment folders
- brand image assets
- machine-specific deployment files

This service package is designed as the minimal public source boundary for the
PDF to Word converter service.