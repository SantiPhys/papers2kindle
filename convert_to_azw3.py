#!/usr/bin/env python3
"""
Convert DOCX files to AZW3 using Calibre's ebook-convert.

Recursively finds .docx files, converts them to AZW3 with metadata
(title, author, tags/collection), and mirrors the folder structure
in the output directory.

Usage:
    python convert_to_azw3.py [options] [directory]

Examples:
    python convert_to_azw3.py papers/pdf/
    python convert_to_azw3.py papers/pdf/ -o papers/azw3/ --dry-run
    python convert_to_azw3.py papers/pdf/ --send-usb /media/Kindle
    python convert_to_azw3.py papers/pdf/ --send-email

Metadata (title, author) is extracted from the filename convention
produced by rename_papers.py (Title_-_Author_et_al..docx), falling
back to DOCX core properties if needed.

The collection name is taken from the first subfolder level under
the input root (e.g. papers/pdf/ai_safety/paper.docx → collection
"ai_safety"). This collection name is both used as a folder in the
AZW3 output and embedded as a metadata tag.
"""

import os
import sys
import re
import json
import hashlib
import pathlib
import subprocess
import argparse
import shutil

TRACKING_FILE = pathlib.Path(__file__).parent / ".converted_docx.json"
EMAIL_TRACKING_FILE = pathlib.Path(__file__).parent / ".emailed.json"
HASH_READ_SIZE = 65536

TARGET_FORMAT = "azw3"


def quick_hash(path):
    """SHA-256 of the first 64 KB of a file."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        h.update(f.read(HASH_READ_SIZE))
    return h.hexdigest()


def load_tracking(path):
    if path.exists():
        with open(path) as f:
            return json.load(f)
    return {}


def save_tracking(data, path):
    with open(path, "w") as f:
        json.dump(data, f, indent=2, sort_keys=True)


def parse_filename_parts(stem):
    parts = re.match(r"^(.+?)_-_(.+)$", stem)
    if parts:
        title_part = parts.group(1).replace("_", " ")
        author_part = parts.group(2).replace("_", " ")
        author_part = re.sub(r"\s*et\s*al\.?\s*$", "", author_part).strip()
        title_part = title_part.strip()
        if title_part and author_part:
            return title_part, author_part
    return None, None


def get_metadata_from_docx(docx_path):
    try:
        from docx import Document
        doc = Document(str(docx_path))
        cp = doc.core_properties
        return cp.title.strip() if cp.title else "", cp.author.strip() if cp.author else ""
    except Exception:
        return "", ""


def determine_collection(docx_path, input_root):
    rel = docx_path.parent.relative_to(input_root)
    parts = rel.parts
    if parts and parts[0]:
        return parts[0].replace("_", " ")
    return ""


def convert_docx_to_azw3(docx_path, output_path, title, authors, tags=None, dry_run=False):
    args = ["ebook-convert", str(docx_path), str(output_path)]
    if title:
        args.extend(["--title", title])
    if authors:
        args.extend(["--authors", authors])
    if tags:
        args.extend(["--tags", tags])
    args.extend(["--language", "en"])

    if dry_run:
        print(f"  WOULD  {' '.join(args)}")
        return True

    print(f"  CONV   {docx_path.name}", end="", flush=True)
    try:
        result = subprocess.run(args, capture_output=True, text=True, timeout=300)
        if result.returncode == 0:
            print(f" → {output_path.name}")
            return True
        else:
            print(f" → ERROR")
            err = result.stderr.strip()
            if err:
                print(f"         {err}")
            return False
    except FileNotFoundError:
        print("\n  ERROR: ebook-convert not found. Install Calibre first.")
        sys.exit(1)
    except subprocess.TimeoutExpired:
        print(f"\n  ERROR: Conversion timed out")
        return False


def load_env():
    env_path = pathlib.Path(__file__).parent / ".env"
    if env_path.exists():
        with open(env_path) as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, val = line.partition("=")
                key = key.strip()
                val = val.strip().strip("\"'")
                if key not in os.environ:
                    os.environ[key] = val


def _convert_to_format(docx_path, output_path, title, authors, tags):
    """Convert a DOCX to a target format using ebook-convert."""
    args = ["ebook-convert", str(docx_path), str(output_path)]
    if title:
        args.extend(["--title", title])
    if authors:
        args.extend(["--authors", authors])
    if tags:
        args.extend(["--tags", tags])
    args.extend(["--language", "en"])

    try:
        result = subprocess.run(args, capture_output=True, text=True, timeout=300)
        if result.returncode != 0:
            print(f"         {result.stderr.strip()}")
        return result.returncode == 0
    except FileNotFoundError:
        print("\n  ERROR: ebook-convert not found. Install Calibre first.")
        sys.exit(1)
    except subprocess.TimeoutExpired:
        print(f"\n  ERROR: Conversion timed out")
        return False


def convert_docx_to_azw3(docx_path, output_path, title, authors, tags=None, dry_run=False):
    args = ["ebook-convert", str(docx_path), str(output_path)]
    if title:
        args.extend(["--title", title])
    if authors:
        args.extend(["--authors", authors])
    if tags:
        args.extend(["--tags", tags])
    args.extend(["--language", "en"])

    if dry_run:
        print(f"  WOULD  {' '.join(args)}")
        return True

    print(f"  CONV   {docx_path.name}", end="", flush=True)
    if _convert_to_format(docx_path, output_path, title, authors, tags):
        print(f" → {output_path.name}")
        return True
    else:
        print(f" → ERROR")
        return False


def send_email(docx_path, output_dir, title, authors, tags, collection=None):
    relay = os.environ.get("SMTP_RELAY", "smtp.gmail.com")
    port = os.environ.get("SMTP_PORT", "587")
    encryption = os.environ.get("SMTP_ENCRYPTION", "TLS")
    username = os.environ.get("SMTP_USERNAME", "")
    password = os.environ.get("SMTP_PASSWORD", "")
    from_addr = os.environ.get("SMTP_FROM", username)
    to_addr = os.environ.get("SMTP_TO", "")

    missing = [k for k, v in [("SMTP_USERNAME", username), ("SMTP_PASSWORD", "(set)" if password else ""), ("SMTP_TO", to_addr)] if not v]
    if missing:
        print(f"  SKIP   {docx_path.name} — email: missing {', '.join(missing)}")
        return False

    # Amazon accepts EPUB via email, NOT AZW3. EPUB sources are sent as-is;
    # DOCX sources are converted to a temporary EPUB first.
    src_is_epub = docx_path.suffix.lower() == ".epub"
    if src_is_epub:
        epub_path = docx_path
    else:
        epub_path = output_dir / f"{docx_path.stem}.epub"
        print(f"  EPUB   {docx_path.name}", end="", flush=True)
        if not _convert_to_format(docx_path, epub_path, title, authors, tags):
            print(" → ERROR (epub conversion failed)")
            return False
        print(f" → {epub_path.name}")

    # Send the EPUB
    subject = collection or "Document"
    args = [
        "calibre-smtp",
        "-r", relay,
        "--port", str(port),
        "-e", encryption,
        "-u", username,
        "-p", password,
        "-a", str(epub_path),
        "-s", subject,
        from_addr, to_addr,
        "",
    ]

    print(f"  EMAIL  {epub_path.name} → {to_addr}", end="", flush=True)
    try:
        result = subprocess.run(args, capture_output=True, text=True, timeout=120)
        sent_ok = result.returncode == 0
        if sent_ok:
            print(" ✓")
        else:
            print(f" ✗ {result.stderr.strip()}")
    except FileNotFoundError:
        print("\n  ERROR: calibre-smtp not found.")
        sent_ok = False

    # Clean up temp EPUB (never delete an EPUB source file)
    if not src_is_epub and epub_path.exists():
        epub_path.unlink()

    return sent_ok


def copy_to_kindle(azw3_path, collection, mount_point):
    dest_root = pathlib.Path(mount_point) / "documents"
    if collection:
        dest_dir = dest_root / collection
    else:
        dest_dir = dest_root
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_path = dest_dir / azw3_path.name
    shutil.copy2(azw3_path, dest_path)
    print(f"  COPY   {azw3_path.name} → {dest_path}")
    return True


def main():
    parser = argparse.ArgumentParser(
        description="Convert DOCX to AZW3 with Calibre",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("input", nargs="?", default=".",
                        help="Root directory to scan for .docx files (default: .)")
    parser.add_argument("--output", "-o", default=None,
                        help="Output directory for AZW3 files (default: parent_of_input/azw3/)")
    parser.add_argument("--dry-run", "-n", action="store_true",
                        help="Preview what would be converted without doing it")
    parser.add_argument("--force", "-f", action="store_true",
                        help="Re-convert even if already converted (bypass tracking)")
    parser.add_argument("--force-email", action="store_true",
                        help="Re-send via email even if already sent (bypass email tracking)")
    parser.add_argument("--tracking", default=None,
                        help=f"Path to tracking file (default: {TRACKING_FILE})")
    parser.add_argument("--send-usb", metavar="MOUNT",
                        help="Copy AZW3 files to a USB-connected Kindle at MOUNT path")
    parser.add_argument("--send-email", action="store_true",
                        help="Send AZW3 files via email (requires SMTP env vars or .env file)")
    parser.add_argument("--no-tags", action="store_true",
                        help="Skip embedding collection tags in metadata (still uses folder structure)")
    args = parser.parse_args()

    load_env()

    input_root = pathlib.Path(args.input).resolve()
    if not input_root.is_dir():
        print(f"ERROR: Input directory not found: {args.input}")
        return 1

    if args.output:
        output_root = pathlib.Path(args.output).resolve()
    else:
        output_root = input_root.parent / "azw3"

    tracking_path = pathlib.Path(args.tracking) if args.tracking else TRACKING_FILE

    # EPUB files (e.g. books) are handled alongside DOCX: converted to AZW3 for
    # the local mirror / USB, and emailed as-is (no intermediate conversion).
    docx_files = sorted(list(input_root.rglob("*.docx")) + list(input_root.rglob("*.epub")))
    docx_files = [f for f in docx_files if not f.name.startswith("~$")]

    if not docx_files:
        print("No .docx or .epub files found.")
        return 0

    tracking = load_tracking(tracking_path)
    known_hashes = tracking.get("hashes", {})

    email_tracking_path = pathlib.Path(args.tracking + ".emailed" if args.tracking else EMAIL_TRACKING_FILE)
    email_tracking = load_tracking(email_tracking_path)
    emailed_hashes = email_tracking.get("hashes", {})

    converted = 0
    skipped = 0
    errors = 0
    emailed = 0
    copied = 0

    for docx_path in docx_files:
        try:
            fhash = quick_hash(docx_path)
        except Exception as e:
            print(f"  SKIP   {docx_path.name} — hash error: {e}")
            errors += 1
            continue

        collection = determine_collection(docx_path, input_root)
        if docx_path.suffix.lower() == ".epub":
            # Keep the EPUB's own embedded title/author metadata.
            title, author = None, None
        else:
            title, author = parse_filename_parts(docx_path.stem)
        if not title and docx_path.suffix.lower() == ".docx":
            title, meta_author = get_metadata_from_docx(docx_path)
            if not author:
                author = meta_author

        rel_path = docx_path.relative_to(input_root)
        out_subdir = output_root / rel_path.parent
        tags = collection if collection and not args.no_tags else None

        # --- Conversion step ---
        if args.force or fhash not in known_hashes:
            out_subdir.mkdir(parents=True, exist_ok=True)
            output_path = out_subdir / f"{docx_path.stem}.{TARGET_FORMAT}"
            success = convert_docx_to_azw3(
                docx_path, output_path,
                title=title, authors=author,
                tags=tags,
                dry_run=args.dry_run,
            )
            if success and not args.dry_run:
                known_hashes[fhash] = str(rel_path)
                converted += 1
            elif not success:
                errors += 1
                continue
        else:
            skipped += 1

        # --- USB copy step (independent) ---
        if args.send_usb:
            out_subdir.mkdir(parents=True, exist_ok=True)
            output_path = out_subdir / f"{docx_path.stem}.{TARGET_FORMAT}"
            if not args.dry_run:
                copy_to_kindle(output_path, collection if not args.no_tags else None, args.send_usb)
                copied += 1
            else:
                print(f"  WOULD  copy {docx_path.name} → {args.send_usb}")

        # --- Email step (independent) ---
        if args.send_email:
            if fhash in emailed_hashes and not args.force_email:
                print(f"  SKIP   {docx_path.name} — already emailed")
            elif args.dry_run:
                print(f"  WOULD  email {docx_path.name}")
            elif send_email(docx_path, out_subdir, title=title, authors=author, tags=tags, collection=collection):
                emailed_hashes[fhash] = str(rel_path)
                emailed += 1

    if not args.dry_run:
        save_tracking({"hashes": known_hashes}, tracking_path)
        save_tracking({"hashes": emailed_hashes}, email_tracking_path)

    parts = [f"Total: {len(docx_files)}"]
    if converted:
        parts.append(f"Converted: {converted}")
    if skipped:
        parts.append(f"Skipped: {skipped}")
    if emailed:
        parts.append(f"Emailed: {emailed}")
    if copied:
        parts.append(f"Copied to Kindle: {copied}")
    if errors:
        parts.append(f"Errors: {errors}")
    print()
    print(", ".join(parts) + ".")
    return 1 if errors > 0 else 0


if __name__ == "__main__":
    sys.exit(main())
