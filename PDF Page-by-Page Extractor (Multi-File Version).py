"""
PDF Page-by-Page Extractor (Multi-File Version)
--------------------------------------------------
Iterates through MULTIPLE PDFs, one file at a time, and for each PDF
stores its pages as a key-value dictionary: {page_number: page_text}

Falls back to OCR automatically for scanned pages.
Each PDF gets its own output JSON file (e.g. "report_pages.json").
A combined JSON covering all PDFs together is also saved.

SETUP:
    pip install pymupdf pytesseract pillow

USAGE:
    Interactive (enter paths one by one, blank line to finish):
        python pdf_page_extractor.py

    OR pass multiple paths directly as arguments:
        python pdf_page_extractor.py "C:\\file1.pdf" "C:\\file2.pdf" "C:\\file3.pdf"
"""

import os
import sys
import io
import json

import fitz  # PyMuPDF
import pytesseract
from PIL import Image

# ---------------------------------------------------------------------------
# CONFIG
# ---------------------------------------------------------------------------
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
OCR_LANG = "eng"
OCR_DPI = 300
MIN_TEXT_LENGTH_FOR_DIRECT_PDF = 30  # below this, treat page as scanned
SAVE_INDIVIDUAL_JSON = True   # save one *_pages.json per PDF
SAVE_COMBINED_JSON = True     # also save one JSON covering all PDFs together

pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


def extract_pdf_pages_as_dict(pdf_path):
    """
    Processes a single PDF page by page.
    Returns: {1: "page 1 text", 2: "page 2 text", ...}
    """
    doc = fitz.open(pdf_path)
    pages_dict = {}

    print(f"  {len(doc)} page(s) found. Processing...")

    for page_num in range(len(doc)):
        page = doc[page_num]
        direct_text = page.get_text().strip()

        if len(direct_text) >= MIN_TEXT_LENGTH_FOR_DIRECT_PDF:
            page_text = direct_text
            method = "direct text"
        else:
            pix = page.get_pixmap(dpi=OCR_DPI)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            page_text = pytesseract.image_to_string(img, lang=OCR_LANG, config="--psm 6").strip()
            method = "OCR (scanned page)"

        page_key = page_num + 1  # 1-indexed, human-friendly page numbers
        pages_dict[page_key] = page_text

        preview = (page_text[:60] + "...") if len(page_text) > 60 else page_text
        print(f"    Page {page_key} [{method}] — {len(page_text)} chars — {preview}")

    doc.close()
    return pages_dict


def get_pdf_paths_from_user():
    """Prompt the user to enter multiple PDF paths, one per line."""
    print("Enter PDF file paths one by one.")
    print("Press Enter on a blank line when you're done:\n")

    paths = []
    while True:
        path = input(f"PDF {len(paths) + 1}: ").strip().strip('"')
        if not path:
            break
        if not os.path.exists(path):
            print(f"  ⚠ File not found, skipping: {path}")
            continue
        if os.path.splitext(path)[1].lower() != ".pdf":
            print(f"  ⚠ Not a PDF file, skipping: {path}")
            continue
        paths.append(path)
    return paths


def main():
    # Get PDF paths either from command-line args or interactive input
    if len(sys.argv) > 1:
        pdf_paths = sys.argv[1:]
    else:
        pdf_paths = get_pdf_paths_from_user()

    if not pdf_paths:
        print("No PDF files provided. Exiting.")
        return

    print(f"\n📂 Processing {len(pdf_paths)} PDF(s)...\n")

    all_files_pages = {}  # {filename: {page_num: page_text}}

    for pdf_path in pdf_paths:
        filename = os.path.basename(pdf_path)
        print(f"Reading: {filename}")

        try:
            pages_dict = extract_pdf_pages_as_dict(pdf_path)
            all_files_pages[filename] = pages_dict

            if SAVE_INDIVIDUAL_JSON:
                output_path = os.path.splitext(pdf_path)[0] + "_pages.json"
                with open(output_path, "w", encoding="utf-8") as f:
                    json.dump(
                        {str(k): v for k, v in pages_dict.items()},
                        f, indent=2, ensure_ascii=False
                    )
                print(f"  💾 Saved: {output_path}")

            print(f"  ✓ Done — {len(pages_dict)} page(s) extracted from {filename}\n")

        except Exception as e:
            print(f"  ✗ Failed to process {filename}: {e}\n")
            all_files_pages[filename] = {}

    # Save one combined JSON covering every PDF processed in this run
    if SAVE_COMBINED_JSON:
        combined_output_path = os.path.join(
            os.path.dirname(pdf_paths[0]) or ".", "all_pdfs_pages_combined.json"
        )
        combined_serializable = {
            filename: {str(k): v for k, v in pages.items()}
            for filename, pages in all_files_pages.items()
        }
        with open(combined_output_path, "w", encoding="utf-8") as f:
            json.dump(combined_serializable, f, indent=2, ensure_ascii=False)
        print(f"💾 Combined JSON (all files) saved to: {combined_output_path}")

    total_pages = sum(len(p) for p in all_files_pages.values())
    print(f"\n✓ All done. {len(pdf_paths)} file(s), {total_pages} total page(s) processed.")

    print("\nExample of how to load and use this later in Python:")
    print("""
    import json

    # Load a single file's pages
    with open("yourfile_pages.json", "r", encoding="utf-8") as f:
        pages = json.load(f)
    print(pages["1"])   # text from page 1 of that file

    # Load the combined JSON covering all files from this run
    with open("all_pdfs_pages_combined.json", "r", encoding="utf-8") as f:
        all_files = json.load(f)
    print(all_files["report.pdf"]["1"])   # page 1 text from report.pdf
    """)


if __name__ == "__main__":
    main()