# Gutools PDF to Word Service

A minimal open-source PDF-to-Word conversion service for the Gutools PDF free basic tool.

This repository contains only the isolated PDF-to-Word service source boundary. It is published so users of the network service can access the corresponding source code for this component.

## Scope

In scope:

- PDF upload validation
- local PDF-to-DOCX conversion adapter
- temporary file handling and cleanup
- DOCX response flow
- source code notices and third-party dependency notes

Out of scope:

- Gutools main website
- Gutools PDF tools full project
- other Gutools tools or products
- payment, account, order, balance, membership, or user-rights systems
- server private settings, secrets, certificates, API keys, or deployment credentials
- user-uploaded files, generated DOCX files, logs, backups, runtime folders, or test materials

## Runtime dependencies

The minimal service declares these runtime dependencies in `requirements.txt`:

- Flask
- PyMuPDF
- python-docx

## License

This repository is licensed under the GNU Affero General Public License v3.0 or later (`AGPL-3.0-or-later`). See `LICENSE` and `AGPL_NOTICE.md`.

## Notes

This service is a free basic conversion component. It is not a full PDF editor, does not provide OCR, and does not promise perfect formatting preservation. Complex PDFs, scanned PDFs, image-only PDFs, protected PDFs, or files with complex tables/layouts may produce limited results.

This repository is intentionally limited to the PDF-to-Word service boundary and does not include Gutools website code, payment systems, order data, user data, server configuration, or unrelated product code.