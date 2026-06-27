# papers2kindle

Convert academic PDFs into Kindle-friendly format.

## Pipeline

| Step | Description | Status |
|------|-------------|--------|
| 1. **Rename** | Extract title/authors from PDFs and rename files accordingly | Done |
| 2. **Convert to DOCX** | Batch-convert PDFs to Word documents using Microsoft Word's PDF reflow | Done |
| 3. **Fix Symbol font** | Fix the "Symbol" font corruption bug that renders English as Greek characters | Done |
| 4. **Convert to AZW3** | Convert DOCX to AZW3 with metadata (title, author, collection tags) and mirrored folder structure | Done |

## Prerequisites

- **Python 3** with the `kindle_pdf` conda environment:
  ```
  conda activate kindle_pdf
  ```
- Python packages: `PyMuPDF`, `arxiv`, `python-docx`
- **Microsoft Word** (Windows only, for PDF→DOCX conversion)
- **Calibre** (for DOCX→AZW3 conversion):
  ```bash
  sudo apt install calibre
  ```

## Usage

### 1. Rename PDFs

```bash
python rename_papers.py [directory]
```

Uses the arXiv API and heuristic extraction to identify paper titles and first authors, then renames PDFs to `Title_-_Author_et_al..pdf` format.

Options:
- `--dry-run` — preview changes without renaming

### 2. Batch convert PDFs to DOCX

```powershell
.\batch_convert.ps1 [-Path <dir>] [-Force]
```

Recursively converts all PDFs under `Path` (default: current directory) to DOCX using Microsoft Word's COM automation.

### 3. Fix Symbol font corruption

```bash
python fix_docx_symbol_font.py [directory]
```

Scans DOCX files for runs using the Symbol font that contain 4+ consecutive ASCII letters (indicating corrupted body text) and switches them to Times New Roman.

Options:
- `--dry-run` / `-n` — preview changes without saving
- `--backup` / `-b` — save `.bak` copies before modifying

### 4. Convert DOCX to AZW3

```bash
python convert_to_azw3.py [directory]
```

Recursively finds all `.docx` files, converts them to AZW3 using Calibre's `ebook-convert`, and mirrors the folder structure in the output. The collection name (parent folder) is embedded as a metadata tag for Kindle Collections support.

Metadata (title, author) is extracted automatically from the filename convention (`Title_-_Author_et_al..docx`), falling back to DOCX core properties if needed.

Options:
- `--dry-run` / `-n` — preview without converting
- `--output` / `-o <dir>` — output directory (default: `azw3/` next to input)
- `--force` / `-f` — re-convert even if already converted
- `--send-usb <mount>` — copy AZW3 files to a USB-connected Kindle
- `--send-email` — send files via email (requires SMTP config, see below)
- `--no-tags` — skip embedding collection tags in metadata

### Sending to Kindle via email

Copy `.env.example` to `.env` and fill in your SMTP credentials:

```bash
cp .env.example .env
# Edit .env with your Gmail app password and Kindle email
```

Then use `--send-email`:

```bash
python convert_to_azw3.py papers/ --send-email
```

**Security**: `.env` is in `.gitignore` so credentials are never committed.

## Organization

Papers are organized by collection under `papers/`:
```
papers/
  pdf/collection1/paper.pdf    ← you organize manually
  pdf/collection2/paper.pdf
  ... (docx alongside pdf after conversion)
azw3/
  collection1/paper.azw3       ← auto-generated (mirrored structure)
  collection2/paper.azw3
```
