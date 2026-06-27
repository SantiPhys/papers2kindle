#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

CONDA_ENV="kindle_pdf"
DIR="."
DRY_RUN=""
SKIP_RENAME=""
SKIP_WORD=""
SKIP_FIX_FONT=""
SKIP_CONVERT=""
SEND_EMAIL="1"
SEND_USB=""

usage() {
    cat <<EOF
Usage: $(basename "$0") [directory] [options]

Run the full papers2kindle pipeline.

Options:
  --dry-run, -n          Preview steps without making changes
  --skip-rename          Skip step 1 (PDF renaming)
  --skip-word            Skip step 2 (PDF->DOCX via Word, for when DOCX already exist)
  --skip-fix-font        Skip step 3 (Symbol font fix)
  --skip-convert         Skip step 4 (DOCX->AZW3 conversion)
  --send-email           Send unsent papers to Kindle via email (default)
  --no-email             Skip email, only produce local AZW3 files
  --send-usb <path>      Pass --send-usb to the AZW3 step
  --conda-env <name>     Conda environment to use (default: kindle_pdf)
  --help, -h             Show this help message

Examples:
  ./pipeline.sh papers/                          Full pipeline (with email)
  ./pipeline.sh papers/ --skip-word              Skip Word (DOCX already exist)
  ./pipeline.sh papers/ --no-email               Full pipeline, no email
  ./pipeline.sh papers/ --dry-run                Preview only
  ./pipeline.sh papers/ --skip-rename --skip-word --skip-fix-font
                                                 Quick re-send of already-processed papers
EOF
    exit 0
}

PASSTHROUGH_ARGS=()

while [[ $# -gt 0 ]]; do
    case "$1" in
        --dry-run|-n) DRY_RUN="--dry-run"; PASSTHROUGH_ARGS+=("$1"); shift ;;
        --skip-rename) SKIP_RENAME="1"; shift ;;
        --skip-word) SKIP_WORD="1"; shift ;;
        --skip-fix-font) SKIP_FIX_FONT="1"; shift ;;
        --skip-convert) SKIP_CONVERT="1"; shift ;;
        --send-email) SEND_EMAIL="1"; PASSTHROUGH_ARGS+=("$1"); shift ;;
        --no-email) SEND_EMAIL=""; shift ;;
        --send-usb) SEND_USB="$2"; PASSTHROUGH_ARGS+=("$1" "$2"); shift 2 ;;
        --conda-env) CONDA_ENV="$2"; shift 2 ;;
        --help|-h) usage ;;
        --*) echo "Unknown option: $1"; usage ;;
        *) DIR="$1"; shift ;;
    esac
done

if [ ! -d "$DIR" ]; then
    echo "ERROR: Directory '$DIR' not found."
    exit 1
fi

echo "=============================================="
echo " papers2kindle pipeline"
echo " Directory: $DIR"
echo " Conda env: $CONDA_ENV"
if [ -n "$DRY_RUN" ]; then echo " Dry run:   yes"; else echo " Dry run:   no"; fi
echo "=============================================="
echo ""

# Activate conda
if ! command -v conda &>/dev/null; then
    echo "ERROR: conda not found. Is it installed?"
    exit 1
fi
eval "$(conda shell.bash hook)"
conda activate "$CONDA_ENV"
echo "Conda env '${CONDA_ENV}' active."
echo ""

STEP=0
FAILED=0

run_step() {
    local label="$1"
    local cmd="$2"
    STEP=$((STEP + 1))
    echo "--- Step $STEP: $label ---"
    if [ -n "$DRY_RUN" ]; then
        echo "  WOULD: $cmd"
    else
        echo "  RUN:   $cmd"
        if ! eval "$cmd"; then
            echo "  FAILED: $label"
            FAILED=$((FAILED + 1))
            return 1
        fi
    fi
    echo ""
}

# Step 1: Rename PDFs
if [ -z "$SKIP_RENAME" ]; then
    run_step "Renaming PDFs" "python rename_papers.py \"$DIR\" $DRY_RUN"
else
    echo "--- Step $((++STEP)): Renaming PDFs --- SKIPPED ---"
    echo ""
fi

# Step 2: Batch convert PDFs to DOCX via Word
if [ -z "$SKIP_WORD" ]; then
    if command -v powershell.exe &>/dev/null; then
        WIN_DIR="$(wslpath -w "$DIR" 2>/dev/null || echo "$DIR")"
        WIN_DIR="${WIN_DIR%\\}"
        PS_SCRIPT="$(wslpath -w "$SCRIPT_DIR/batch_convert.ps1" 2>/dev/null || echo "$SCRIPT_DIR/batch_convert.ps1")"
        PS_SCRIPT="${PS_SCRIPT%\\}"
        run_step "PDF->DOCX (Word)" "powershell.exe -ExecutionPolicy Bypass -File \"$PS_SCRIPT\" -Path \"$WIN_DIR\" ${DRY_RUN:+ -WhatIf}"
    else
        echo "--- Step $((++STEP)): PDF->DOCX (Word) --- SKIPPED (no powershell.exe; run on Windows) ---"
        echo ""
    fi
else
    echo "--- Step $((++STEP)): PDF->DOCX (Word) --- SKIPPED ---"
    echo ""
fi

# Step 3: Fix Symbol font
if [ -z "$SKIP_FIX_FONT" ]; then
    run_step "Fixing Symbol font" "python fix_docx_symbol_font.py \"$DIR\" $DRY_RUN"
else
    echo "--- Step $((++STEP)): Fixing Symbol font --- SKIPPED ---"
    echo ""
fi

# Step 4: Convert to AZW3
if [ -z "$SKIP_CONVERT" ]; then
    EXTRA=""
    [ -n "$SEND_EMAIL" ] && EXTRA="$EXTRA --send-email"
    [ -n "$SEND_USB" ] && EXTRA="$EXTRA --send-usb \"$SEND_USB\""
    run_step "Converting to AZW3" "python convert_to_azw3.py \"$DIR\" $DRY_RUN $EXTRA"
else
    echo "--- Step $((++STEP)): Converting to AZW3 --- SKIPPED ---"
    echo ""
fi

# Summary
echo "=============================================="
if [ "$FAILED" -gt 0 ]; then
    echo " Pipeline finished with $FAILED failed step(s)."
    exit 1
elif [ -z "$DRY_RUN" ]; then
    echo " Pipeline completed successfully."
else
    echo " Dry-run complete. No changes made."
fi
echo "=============================================="
