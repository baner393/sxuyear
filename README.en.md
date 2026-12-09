# SXUPaper Thesis Formatter (Open-Source Edition)

[简体中文](README.md) · English


A Markdown-to-DOCX formatting engine for Shanxi University of Finance and Economics coursework papers. To try the full Windows client, visit <https://sxupaper.b100.top/>.

## What this repository includes

- The formatter (`engine/backend/thesis_builder`) and the tools for DOCX import (`docx_import`), outline and metadata editing, styles, and template merging.
- The local FastAPI API (`engine/backend/api`) for conversion, PDF preview, export, and input listing.
- Regression tests and anonymized fixtures (`engine/backend/tests`).

The official school templates, AI rewriting and content optimization services, account and payment systems, template entitlements, admin console, and desktop client are not included. Provide your own school template DOCX to generate a finished document; authorized templates are distributed through the official client.

## Quick start

On Windows with Python 3.10 or later:

```powershell
cd engine/backend
python -m venv .venv
.venv/Scripts/python.exe -m pip install -e ".[dev]"
.venv/Scripts/python.exe -m uvicorn api.main:app --reload --host 127.0.0.1 --port 8000
.venv/Scripts/python.exe -m pytest tests -q
```

Final DOCX/PDF rendering on Windows requires Microsoft Word. There is no silent fallback to WPS or LibreOffice. Preview and export use `engine/backend/scripts/docx2pdf.ps1`.

## API

| Endpoint | Purpose |
|---|---|
| `POST /api/convert` | Convert Markdown to a final DOCX with caching |
| `POST /api/preview` | Generate a PDF preview using the fast path and cache |
| `POST /api/export-pdf` | Export the final DOCX and PDF |
| `GET /api/pdf/{title}` | Retrieve a PDF |
| `GET /api/inputs` | List available input papers |
| `GET /api/report` | Retrieve conversion and preview reports |

## Repository layout

`engine/backend/api` contains the routes; `thesis_builder` contains the formatter, `scripts` contains Word automation, and `tests` contains regressions and fixtures. Under `deploy/`, `promo/` holds the product landing page and `release-installer.ps1` packages the installer and release metadata.

## License

[MIT](LICENSE), for code in this repository only. It grants no rights to the proprietary modules or templates.
