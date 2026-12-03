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

Recursively finds all `.docx` files, converts them to AZW3 using Calibre's `ebook-convert`, and mirrors the folder structure in the output. The collection name (parent folder) is embedded as a metadata tag.

Metadata (title, author) is extracted automatically from the filename convention (`Title_-_Author_et_al..docx`), falling back to DOCX core properties if needed.

**EPUB files** (e.g. ebooks) placed anywhere under the input directory are also picked up. They keep their own embedded title/author metadata, are converted to AZW3 for the local mirror / USB, and are emailed **as-is** with `--send-email` (Amazon accepts EPUB natively, so no conversion is needed). `*.epub` is git-ignored so books are never committed.

Options:
- `--dry-run` / `-n` — preview without converting
- `--output` / `-o <dir>` — output directory (default: `azw3/` next to input)
- `--force` / `-f` — re-convert even if already converted
- `--send-usb <mount>` — copy AZW3 files to a USB-connected Kindle
- `--send-email` — send files via email (see below; converts to EPUB for sending since Amazon no longer accepts AZW3 via email)
- `--no-tags` — skip embedding collection tags in metadata

### Sending to Kindle via email

Copy `.env.example` to `.env` and fill in your SMTP credentials (`.env` is parsed by the Python scripts, not sourced by bash, so values with spaces — like Gmail app passwords — need no quoting):

```bash
cp .env.example .env
# Edit .env with your Gmail app password and Kindle email
```

Then use `--send-email`:

```bash
python convert_to_azw3.py papers/ --send-email
```

The script temporarily converts each DOCX to EPUB (since Amazon's Send-to-Kindle service only accepts EPUB, not AZW3), sends it, and cleans up the temp file. The AZW3 files are kept locally for USB transfer.

**Security**: `.env` is in `.gitignore` so credentials are never committed.

### Full pipeline (one command)

```bash
./pipeline.sh [directory] [options]
```

Runs all 4 steps sequentially. Common usage:

```bash
# First time: full pipeline
./pipeline.sh papers/

# Already have DOCX files? Skip the Word step
./pipeline.sh papers/ --skip-word

# Already processed everything? Just email new papers
./pipeline.sh papers/ --skip-rename --skip-word --skip-fix-font --send-email
```

Options:
- `--dry-run` / `-n` — preview without changing anything
- `--skip-rename` — skip PDF renaming
- `--skip-word` — skip PDF→DOCX (when DOCX already exist)
- `--skip-fix-font` — skip Symbol font fix
- `--skip-convert` — skip DOCX→AZW3 conversion
- `--send-email` — send files via email at the end
- `--send-usb <mount>` — copy to USB-connected Kindle at the end

## Organization

Papers are organized by collection under `papers/`:
```
papers/
  collection1/paper.pdf        ← you organize manually
  collection1/paper.docx       ← auto-generated (alongside pdf)
  collection2/paper.pdf
  collection2/paper.docx
azw3/
  collection1/paper.azw3       ← auto-generated (mirrored structure)
  collection2/paper.azw3
```

## Kindle Collections

Collection tags are embedded in each AZW3 file's metadata. However, **programmatic creation of Kindle collections requires a jailbroken device** — Amazon locks the `collections.json` file on stock firmware.

| Approach | Jailbreak needed | Status |
|----------|-----------------|--------|
| Manual collections on-device | No | Works now (do it on the Kindle) |
| Tags in AZW3 metadata | No | Already implemented |
| Subfolder grouping via USB | No | Already implemented (`--send-usb`) |
| Auto-collections via LibrarianSync | **Yes** | Future (after jailbreak) |

If you jailbreak your Kindle in the future, install [LibrarianSync](https://github.com/barsanuphe/librariansync) and the Calibre Kindle Collections plugin to auto-generate collections from tags.
