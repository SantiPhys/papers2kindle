"""
Recursively find .docx files and fix the "Symbol" font issue.

Word's PDF converter sometimes assigns the Symbol font to body text,
causing normal English to render as Greek/symbol characters. This script
detects such runs and changes the font to Times New Roman, while keeping
short symbol runs (e.g. standalone Greek letters like μ, α, β) intact.

The fix handles both runs that explicitly use Symbol font AND runs that
inherit Symbol from a paragraph style (e.g. Heading1, Heading2, ...).
"""

import os
import sys
import re
import shutil
import glob
import zipfile
import xml.etree.ElementTree as ET

from docx import Document
from docx.oxml.ns import qn


# Font attributes to check in w:rFonts
_FONT_ATTRS = [qn('w:ascii'), qn('w:hAnsi'), qn('w:eastAsia'), qn('w:cs')]

# Target font to replace Symbol with
TARGET_FONT = 'Times New Roman'


def _has_long_ascii_sequence(text: str) -> bool:
    """Return True if text contains 4+ consecutive ASCII letters (A-Za-z).

    This distinguishes corrupted body text (e.g. "Free energy") from
    intentional uses of the Symbol font like a standalone Greek mu "μ".
    """
    return bool(re.search(r'[A-Za-z]{4,}', text))


def _get_symbol_style_ids(docx_path: str) -> set:
    """Build a set of style IDs that effectively use Symbol font.

    Resolves w:basedOn inheritance chains (if style A is based on style B
    and B uses Symbol, then A is also treated as a Symbol style).
    """
    with zipfile.ZipFile(docx_path) as z:
        with z.open('word/styles.xml') as f:
            tree = ET.parse(f)

    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    qn_w = lambda tag: '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}' + tag

    based_on = {}
    direct_symbol = {}

    for style in tree.findall('.//w:style', ns):
        style_id = style.get(qn_w('styleId'))
        if style_id is None:
            continue
        direct_symbol[style_id] = False
        based_on[style_id] = None

        bo = style.find('w:basedOn', ns)
        if bo is not None:
            based_on[style_id] = bo.get(qn_w('val'))

        rpr = style.find('w:rPr', ns)
        if rpr is not None:
            rf = rpr.find('w:rFonts', ns)
            if rf is not None:
                for attr in _FONT_ATTRS:
                    val = rf.get(attr)
                    if val and val.lower() == 'symbol':
                        direct_symbol[style_id] = True

    # Check docDefaults (default run properties)
    doc_defs = tree.find('.//w:docDefaults', ns)
    if doc_defs is not None:
        rpr_def = doc_defs.find('w:rPrDefault/w:rPr', ns)
        if rpr_def is not None:
            rf_def = rpr_def.find('w:rFonts', ns)
            if rf_def is not None:
                for attr in _FONT_ATTRS:
                    val = rf_def.get(attr)
                    if val and val.lower() == 'symbol':
                        direct_symbol['__doc_default__'] = True

    def _inherits_symbol(sid, visited=None):
        if sid is None or sid not in direct_symbol:
            return False
        if visited is None:
            visited = set()
        if sid in visited:
            return False
        visited.add(sid)
        if direct_symbol[sid]:
            return True
        return _inherits_symbol(based_on.get(sid), visited)

    return {sid for sid in direct_symbol if _inherits_symbol(sid)}


def _effective_font_is_symbol(run, para_elem, symbol_style_ids: set) -> bool:
    """Check if a run's effective font is Symbol.

    Resolution order:
      1. Run-level rPr/rFonts (explicit font)
      2. Paragraph-level pPr/rPr/rFonts
      3. Paragraph style (w:pStyle) -> look up in symbol_style_ids
    """
    # 1. Run-level rPr/rFonts
    rpr = run._element.find(qn('w:rPr'))
    rfonts = rpr.find(qn('w:rFonts')) if rpr is not None else None

    if rfonts is not None:
        for attr in _FONT_ATTRS:
            current = rfonts.get(attr)
            if current and current.lower() == 'symbol':
                return True
        # Run explicitly sets fonts and none is Symbol -> respect that
        return False

    # 2. Paragraph-level pPr/rPr/rFonts
    ppr = para_elem.find(qn('w:pPr'))
    if ppr is not None:
        rpr_para = ppr.find(qn('w:rPr'))
        if rpr_para is not None:
            rf_para = rpr_para.find(qn('w:rFonts'))
            if rf_para is not None:
                for attr in _FONT_ATTRS:
                    current = rf_para.get(attr)
                    if current and current.lower() == 'symbol':
                        return True

        # 3. Paragraph style
        pStyle = ppr.find(qn('w:pStyle'))
        if pStyle is not None:
            style_id = pStyle.get(qn('w:val'))
            if style_id and style_id in symbol_style_ids:
                return True

    return False


def _fix_run(run) -> bool:
    """Set TARGET_FONT on all font attributes, creating elements if needed.

    Returns True if any attribute was changed.
    """
    rpr = run._element.find(qn('w:rPr'))
    if rpr is None:
        rpr = run._element.makeelement(qn('w:rPr'), {})
        run._element.insert(0, rpr)

    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = rpr.makeelement(qn('w:rFonts'), {})
        rpr.insert(0, rfonts)

    changed = False
    for attr in _FONT_ATTRS:
        current = rfonts.get(attr)
        if current is None or current.lower() == 'symbol':
            rfonts.set(attr, TARGET_FONT)
            changed = True
    return changed


def _iter_runs(doc: Document):
    """Yield (run, paragraph_element) pairs from paragraphs, tables, headers, footers."""
    for para in doc.paragraphs:
        for run in para.runs:
            yield run, para._element

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        yield run, para._element

    for section in doc.sections:
        for para in section.header.paragraphs:
            for run in para.runs:
                yield run, para._element
        for para in section.footer.paragraphs:
            for run in para.runs:
                yield run, para._element


def fix_docx(docx_path: str, dry_run: bool = False, backup: bool = False) -> int:
    """
    Fix Symbol font usage in a single .docx file.

    Args:
        docx_path: Path to the .docx file.
        dry_run: If True, only report what would change without saving.
        backup: If True, save a .bak copy before modifying.

    Returns:
        Number of text runs modified.
    """
    symbol_style_ids = _get_symbol_style_ids(docx_path)
    doc = Document(docx_path)
    modified = 0

    for run, para_elem in _iter_runs(doc):
        if _effective_font_is_symbol(run, para_elem, symbol_style_ids) and _has_long_ascii_sequence(run.text):
            _fix_run(run)
            modified += 1

    if modified > 0 and not dry_run:
        if backup:
            bak_path = docx_path + '.bak'
            if not os.path.exists(bak_path):
                shutil.copyfile(docx_path, bak_path)
        doc.save(docx_path)

    return modified


def fix_all(root_dir: str, dry_run: bool = False, backup: bool = False) -> tuple:
    """
    Recursively find and fix all .docx files under root_dir.

    Returns:
        (fixed_count, error_count, total_count)
    """
    docx_files = glob.glob(os.path.join(root_dir, '**', '*.docx'), recursive=True)
    total = len(docx_files)
    fixed = 0
    errors = 0

    for path in sorted(docx_files):
        try:
            n = fix_docx(path, dry_run=dry_run, backup=backup)
            if n > 0:
                label = "DRY-RUN" if dry_run else "FIXED"
                print(f"  {label}  {n} run(s) → {path}")
                fixed += 1
            else:
                print(f"  OK    {path}  (no changes)")
        except Exception as e:
            print(f"  ERROR {path}  {e}", file=sys.stderr)
            errors += 1

    return fixed, errors, total


def main():
    args = sys.argv[1:]
    root = '.'
    dry_run = False
    backup = False

    i = 0
    while i < len(args):
        if args[i] in ('--dry-run', '-n'):
            dry_run = True
        elif args[i] in ('--backup', '-b'):
            backup = True
        else:
            root = args[i]
        i += 1

    print(f"Scanning .docx files under: {root}")
    print(f"Heuristic: fix Symbol runs containing 4+ consecutive ASCII letters")
    print(f"Target font: {TARGET_FONT}")
    print(f"Backups: {'ON (--backup / -b)' if backup else 'OFF'}")
    print(f"Mode: {'DRY RUN (no changes)' if dry_run else 'LIVE'}")
    print()

    fixed, errors, total = fix_all(root, dry_run=dry_run, backup=backup)

    print()
    print(f"Total .docx files: {total}")
    print(f"Files with fixes:  {fixed}")
    print(f"Errors:            {errors}")
    if backup and not dry_run and fixed > 0:
        print(f"Backups created:   {fixed} (original.docx → original.docx.bak)")

    return 1 if errors > 0 else 0


if __name__ == '__main__':
    sys.exit(main())
