"""
PDF Page-by-Page Extractor
----------------------------
Iterates through a PDF one page at a time and stores each page's text
as a key-value pair: {page_number: page_text}

Falls back to OCR automatically for scanned pages.

SETUP:
    pip install pymupdf pytesseract pillow

USAGE:
    python pdf_page_extractor.py "C:\\path\\to\\your\\file.pdf"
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

pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


def extract_pdf_pages_as_dict(pdf_path):
    """
    Returns: {1: "page 1 text", 2: "page 2 text", ...}
    """
    doc = fitz.open(pdf_path)
    pages_dict = {}

    print(f"PDF has {len(doc)} page(s). Processing...\n")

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
        print(f"Page {page_key} [{method}] — {len(page_text)} chars — {preview}")

    doc.close()
    return pages_dict


def main():
    if len(sys.argv) > 1:
        pdf_path = sys.argv[1]
    else:
        pdf_path = input("Enter path to PDF file: ").strip().strip('"')

    if not os.path.exists(pdf_path):
        print(f"File not found: {pdf_path}")
        return

    pages_dict = extract_pdf_pages_as_dict(pdf_path)

    # Save as JSON next to the original PDF
    output_path = os.path.splitext(pdf_path)[0] + "_pages.json"
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(pages_dict, f, indent=2, ensure_ascii=False)

    print(f"\n✓ Done. {len(pages_dict)} page(s) saved as key-value pairs.")
    print(f"💾 Output file: {output_path}")
    print("\nExample of how to load and use this later in Python:")
    print("""
    import json
    with open("yourfile_pages.json", "r", encoding="utf-8") as f:
        pages = json.load(f)

    print(pages["1"])   # prints text from page 1
    print(pages["5"])   # prints text from page 5
    """)


if __name__ == "__main__":
    main()
