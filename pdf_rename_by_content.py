"""
pdf_rename_by_content.py

Goes through every PDF in a folder, reads its text page-by-page,
finds a specific field (e.g. "Invoice No: 1234", "Name: John Doe",
"ID: ABC-001") inside the content, and renames/copies the file to
match that value. Also dumps everything into one JSON so you have a
key-value record of: original file -> extracted field -> per-page text.

Install dependency once:
    pip install pypdf --break-system-packages

Usage:
    python pdf_rename_by_content.py --input ./pdfs --output ./renamed
    python pdf_rename_by_content.py --input ./pdfs --output ./renamed --dry-run
"""

import argparse
import json
import re
from pathlib import Path

from pypdf import PdfReader

# ---------------------------------------------------------------------------
# CONFIG: edit this list to match whatever field appears in YOUR PDFs.
# Each pattern is tried in order on the full text of the PDF; the first
# one that matches wins. Use a named group called (?P<value>...).
# Examples included below for "Invoice No", "ID", and "Name" — keep the
# ones that apply to your documents, delete/add others as needed.
# ---------------------------------------------------------------------------
FIELD_PATTERNS = [
    r"Invoice\s*(?:No|Number|#)\s*[:\-]?\s*(?P<value>[A-Za-z0-9\-_/]+)",
    r"\bID\s*[:\-]?\s*(?P<value>[A-Za-z0-9\-_/]+)",
    r"Name\s*[:\-]?\s*(?P<value>[A-Za-z][A-Za-z\s\.]{2,40})",
]


def extract_text_per_page(pdf_path: Path) -> dict:
    """Returns {page_number (1-based): page_text}."""
    reader = PdfReader(str(pdf_path))
    pages = {}
    for i, page in enumerate(reader.pages, start=1):
        try:
            pages[i] = page.extract_text() or ""
        except Exception as e:
            pages[i] = f"[ERROR extracting page {i}: {e}]"
    return pages


def find_field(full_text: str) -> str | None:
    """Tries each pattern in FIELD_PATTERNS, returns first match's value."""
    for pattern in FIELD_PATTERNS:
        match = re.search(pattern, full_text, re.IGNORECASE)
        if match:
            return match.group("value").strip()
    return None


def sanitize_filename(name: str) -> str:
    """Makes an extracted value safe to use as a filename."""
    name = name.strip()
    name = re.sub(r"[^\w\-. ]", "_", name)   # replace illegal chars
    name = re.sub(r"\s+", "_", name)         # spaces -> underscore
    name = name.strip("_.")
    return name[:100] if name else "unnamed"


def unique_path(directory: Path, stem: str, suffix: str) -> Path:
    """Avoids overwriting if two PDFs extract the same name."""
    candidate = directory / f"{stem}{suffix}"
    n = 1
    while candidate.exists():
        candidate = directory / f"{stem}_{n}{suffix}"
        n += 1
    return candidate


def main():
    parser = argparse.ArgumentParser(description="Rename PDFs based on a field found in their content.")
    parser.add_argument("--input", required=True, help="Folder containing the source PDFs")
    parser.add_argument("--output", required=True, help="Folder to write renamed copies into")
    parser.add_argument("--dry-run", action="store_true", help="Don't copy/rename, just show what would happen")
    args = parser.parse_args()

    input_dir = Path(args.input)
    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    pdf_files = sorted(input_dir.glob("*.pdf"))
    if not pdf_files:
        print(f"No PDFs found in {input_dir}")
        return

    # This is the master key-value store: one entry per PDF.
    results = {}

    for pdf_path in pdf_files:
        print(f"\nProcessing: {pdf_path.name}")
        pages = extract_text_per_page(pdf_path)
        full_text = "\n".join(pages.values())

        extracted_value = find_field(full_text)
        new_name = sanitize_filename(extracted_value) if extracted_value else None

        results[pdf_path.name] = {
            "extracted_value": extracted_value,
            "suggested_filename": f"{new_name}.pdf" if new_name else None,
            "pages": pages,   # key-value: page number -> page text
        }

        if not extracted_value:
            print("  No matching field found — leaving file untouched, check FIELD_PATTERNS.")
            continue

        print(f"  Found value: '{extracted_value}' -> {new_name}.pdf")

        if not args.dry_run:
            dest = unique_path(output_dir, new_name, ".pdf")
            dest.write_bytes(pdf_path.read_bytes())
            results[pdf_path.name]["renamed_to"] = dest.name
            print(f"  Saved as: {dest}")

    # Save the full key-value record (original name, matched value, page text)
    report_path = output_dir / "_extraction_report.json"
    with open(report_path, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)

    print(f"\nDone. {len(pdf_files)} PDFs processed.")
    print(f"Full report (per-page text + matched values) saved to: {report_path}")


if __name__ == "__main__":
    main()