#!/usr/bin/env python3
"""Rename PDFs by paper title and first author.

Usage: python rename_papers.py [directory]
"""

import re
import sys
import os
import json
import hashlib
import pathlib

import fitz
import arxiv

TRACKING_FILE = pathlib.Path(__file__).parent / ".renamed_papers.json"

AFFIL_KEYWORDS = (
    "university", "institute", "lab", "laboratory", "school", "college",
    "department", "center", "centre", "corp", "inc", "ltd", "gmbh",
    "ai research", "google", "microsoft", "meta", "deepmind", "openai",
    "anthropic", "eleos", "mila", "cifar",
)


def extract_from_arxiv(text):
    """Try to find arXiv ID and use the arXiv API."""
    m = re.search(r"arXiv:(\d{4}\.\d{4,5}(?:v\d+)?)", text)
    if not m:
        return None
    paper_id = m.group(1)
    try:
        client = arxiv.Client()
        search = arxiv.Search(id_list=[paper_id])
        result = next(client.results(search))
        authors = [a.name for a in result.authors]
        title = result.title.strip().rstrip(".")
        return title, authors
    except (StopIteration, Exception):
        return None


def is_affiliation(line):
    line_lower = line.lower().strip()
    if not line_lower:
        return True
    if re.match(r"^[\d,;:/@.()\-\s]+$", line):
        return True
    if re.search(r"@", line):
        return True
    if any(kw in line_lower for kw in AFFIL_KEYWORDS):
        return True
    return False


CAP_STOP_WORDS = {
    "the", "this", "that", "these", "those", "with", "from", "which",
    "when", "where", "what", "how", "why", "there", "their", "they",
    "have", "has", "had", "not", "but", "for", "and", "are", "was",
    "were", "been", "can", "will", "all", "each", "every", "some",
    "philosophy", "psychology", "science", "biology", "physics",
}
PREFIXES = {"von", "van", "de", "del", "della", "da", "dos", "do", "mac", "mc", "o'"}


def is_author_name(line):
    """Check if a line looks like a plausible author name."""
    if not line:
        return False
    words = line.split()
    if len(words) < 2 or len(words) > 4:
        return False
    # All words should be capitalized or known prefixes
    for w in words:
        clean = w.strip(".,†‡*§¶#")
        if not clean:
            continue
        if clean.lower() in PREFIXES:
            continue
        # Skip initials like "J." or "A."
        if re.match(r"^[A-Z]\.$", clean):
            continue
        if not clean[0].isupper():
            return False
    # Reject lines with common English non-name words
    if any(w.lower() in CAP_STOP_WORDS for w in words):
        return False
    return True


def is_body_text(line):
    """Check if a line is likely body text (not a title or author name)."""
    if len(line.split()) > 15:
        return True
    if line[0].islower():
        return True
    if line.lower().startswith(("in ", "the ", "we ", "this ", "our ", "these ", "there ",
                                "however", "although", "despite", "while ", "but ", "for ",
                                "such ", "with ", "from ", "that ", "which ", "when ")):
        return True
    if line.count(",") > 3 or ";" in line:
        return True
    return False


def heuristic_extract(text):
    """Extract title and authors from first-page text heuristically."""
    lines = [l.strip() for l in text.split("\n") if l.strip()]

    # Filter out obvious header/non-content lines
    content_lines = []
    for l in lines:
        if re.match(r"^arXiv:", l):
            continue
        if re.match(r"^\d+$", l) and len(l) < 6:
            continue
        if re.match(r"^https?://", l, re.I):
            continue
        if re.match(r"^doi:", l, re.I):
            continue
        content_lines.append(l)

    if not content_lines:
        return None

    # Title is first content line (before "Abstract")
    title_end = None
    for i, l in enumerate(content_lines):
        if l.lower().startswith("abstract"):
            title_end = i
            break

    candidates = content_lines[:title_end] if title_end else content_lines

    # First line is the title
    if not candidates:
        return None
    title = candidates[0].rstrip(".")

    # Collect author candidates (lines after title, before abstract/body text)
    author_lines = []
    for l in candidates[1:]:
        if is_affiliation(l):
            continue
        if is_body_text(l):
            break
        if l.lower().startswith(("abstract", "introduction", "1 ")):
            break
        author_lines.append(l)

    # Parse authors: split by common delimiters
    authors = []
    for al in author_lines:
        parts = re.split(r"\s*,\s*|\s+and\s+|\s*;\s*", al)
        for p in parts:
            p = p.strip().rstrip(".,†‡*§¶#")
            if p and is_author_name(p):
                authors.append(p)

    authors = [a for a in authors if not re.match(r"^[\d*†‡§¶#\s]+$", a) and len(a) > 1]

    if not authors:
        return None

    return title, authors


def extract_title_authors(pdf_path):
    """Try to extract title and author list from a PDF."""
    doc = fitz.open(pdf_path)

    # 1) Check PDF metadata
    meta_title = doc.metadata.get("title", "").strip()
    if meta_title:
        doc.close()
        return meta_title, []

    # 2) Extract text from first page
    text = doc[0].get_text("text")
    doc.close()

    if not text.strip():
        return None

    # 3) Try arXiv API
    result = extract_from_arxiv(text)
    if result:
        return result

    # 4) Fallback heuristic
    result = heuristic_extract(text)
    if result:
        return result

    return None


def sanitize_filename(title, first_author, num_authors):
    """Create a filesystem-safe filename."""
    suffix = f" - {first_author}" if first_author else ""
    if num_authors > 1:
        suffix += " et al."
    base = f"{title}{suffix}"
    base = re.sub(r'[<>:"/\\|?*]', " ", base)
    base = re.sub(r"\s+", " ", base).strip()
    base = base.replace(" ", "_")
    if len(base) > 200:
        base = base[:200].rstrip("_")
    return base + ".pdf"


HASH_READ_SIZE = 65536


def quick_hash(path):
    """SHA-256 of the first 64 KB of a file."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        h.update(f.read(HASH_READ_SIZE))
    return h.hexdigest()


def load_tracking():
    if TRACKING_FILE.exists():
        with open(TRACKING_FILE) as f:
            return json.load(f)
    return {}


def save_tracking(data):
    with open(TRACKING_FILE, "w") as f:
        json.dump(data, f, indent=2, sort_keys=True)


def unique_path(target_dir, base_name):
    """Return a path that doesn't exist, appending (N) if needed."""
    path = target_dir / base_name
    if not path.exists():
        return path
    stem = path.stem
    for i in range(1, 100):
        candidate = target_dir / f"{stem} ({i}).pdf"
        if not candidate.exists():
            return candidate
    return path


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    dry_run = "--dry-run" in sys.argv

    target = args[0] if args else "."
    root = pathlib.Path(target).resolve()

    pdfs = sorted(root.rglob("*.pdf"))
    if not pdfs:
        print("No PDFs found.")
        return

    tracking = load_tracking()
    known_hashes = tracking.get("hashes", {})
    seen_this_run = {}

    for pdf_path in pdfs:
        try:
            fhash = quick_hash(pdf_path)
        except Exception as e:
            print(f"  SKIP  {pdf_path.name} — hash error: {e}")
            continue

        # Already renamed in a prior run?
        if fhash in known_hashes:
            print(f"  SKIP  {pdf_path.name} — already renamed to \"{known_hashes[fhash]}\"")
            continue

        # Duplicate within this run?
        if fhash in seen_this_run:
            pdf_path.unlink()
            print(f"  DEL   {pdf_path.name} — duplicate of \"{seen_this_run[fhash]}\"")
            continue

        try:
            result = extract_title_authors(str(pdf_path))
        except Exception as e:
            print(f"  SKIP  {pdf_path.name} — error: {e}")
            continue

        if not result:
            print(f"  SKIP  {pdf_path.name} — could not extract title/authors")
            continue

        title, authors = result
        first_author = authors[0] if authors else ""
        new_name = sanitize_filename(title, first_author, len(authors))

        if pdf_path.name == new_name:
            continue

        new_path = unique_path(pdf_path.parent, new_name)

        if dry_run:
            print(f"  WOULD  {pdf_path.name} → {new_path.name}")
        else:
            pdf_path.rename(new_path)
            print(f"  OK    {pdf_path.name} → {new_path.name}")
            known_hashes[fhash] = new_path.name
            seen_this_run[fhash] = new_path.name

    if not dry_run:
        save_tracking({"hashes": known_hashes})


if __name__ == "__main__":
    main()
