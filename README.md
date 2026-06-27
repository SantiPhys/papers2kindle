# papers2kindle

Convert academic PDFs into Kindle-friendly format.

## Pipeline

| Step | Description | Status |
|------|-------------|--------|
| 1. **Rename** | Extract title/authors from PDFs and rename files accordingly | Done |
| 2. **Convert to DOCX** | Batch-convert PDFs to Word documents using Microsoft Word's PDF reflow | Done |
| 3. **Fix Symbol font** | Fix the "Symbol" font corruption bug that renders English as Greek characters | Done |
| 4. **Convert to AZW3** | Convert DOCX to AZW3 with metadata and collections (Calibre or custom) | Todo |

## Prerequisites

- **Python 3** with the `kindle_pdf` conda environment:
  ```
  conda activate kindle_pdf
  ```
- Python packages: `PyMuPDF`, `arxiv`, `python-docx`
- **Microsoft Word** (Windows only, for PDF→DOCX conversion)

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

## Organization

Papers are organized by column layout:
- `1col/` — single-column papers
- `2col/` — two-column papers
- `mixed/` — mixed/unusual layouts
