"""
Multi-File Reader & AI Summarizer (with Page-by-Page PDF Extraction)
----------------------------------------------------------------------
Reads multiple files (PDFs, images, Word docs, PowerPoint decks) one by
one, extracts text from each, then sends the combined content to Claude
to generate one AI summary/conclusion across all the documents.

NEW IN THIS VERSION:
    For every PDF, the script now iterates page by page and stores each
    page's text as a key-value pair: {page_number: page_text}.
    This per-page dictionary is:
      1. Saved as its own JSON file (e.g. "report_pages.json")
      2. Used to build the combined text for the AI summary (so the AI
         summary still sees the full document, just assembled from the
         per-page dict instead of one flat blob)

SETUP (run once):
    pip install pymupdf python-docx python-pptx pytesseract pillow anthropic

    Install Tesseract OCR (Windows): https://github.com/UB-Mannheim/tesseract/wiki
    Set the TESSERACT_PATH below to match your install location.

    Set your Anthropic API key as an environment variable:
        Windows (PowerShell):  $env:ANTHROPIC_API_KEY="your-key-here"
        Mac/Linux:              export ANTHROPIC_API_KEY="your-key-here"

USAGE:
    python multi_file_summarizer.py
    (then enter file paths when prompted, one per line, blank line to finish)

    OR pass paths directly as arguments:
    python multi_file_summarizer.py "C:\\file1.pdf" "C:\\file2.docx" "C:\\file3.png"
"""

import os
import sys
import io
import json

import pytesseract
from PIL import Image
import fitz  # PyMuPDF
import docx  # python-docx
from pptx import Presentation  # python-pptx
import anthropic

# ---------------------------------------------------------------------------
# CONFIG — adjust these for your machine
# ---------------------------------------------------------------------------
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
OCR_LANG = "eng"          # change to "hin+eng" if documents contain Hindi
OCR_DPI = 300              # higher = better OCR accuracy, slower processing
MIN_TEXT_LENGTH_FOR_DIRECT_PDF = 30  # if a PDF page has less text than this,
                                      # it's probably scanned -> use OCR instead
SAVE_PDF_PAGE_JSON = True  # set False if you don't want a *_pages.json per PDF

pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


# ---------------------------------------------------------------------------
# TEXT EXTRACTION FUNCTIONS
# ---------------------------------------------------------------------------

def extract_text_from_image(path):
    """OCR an image file using Tesseract."""
    img = Image.open(path)
    text = pytesseract.image_to_string(img, lang=OCR_LANG, config="--psm 6")
    return text.strip()


def extract_pdf_pages_as_dict(path, save_json=SAVE_PDF_PAGE_JSON):
    """
    Iterates through a PDF page by page and returns the extracted text
    as a key-value dictionary: {page_number: page_text}.

    Each page is processed independently:
      - If the page has real selectable text, it's extracted directly.
      - If the page looks scanned (little/no text), it falls back to OCR
        for that specific page only.

    Parameters:
        path (str): path to the PDF file
        save_json (bool): if True, saves the result as a .json file
                           next to the original PDF

    Returns:
        dict: {1: "page 1 text...", 2: "page 2 text...", ...}
    """
    doc = fitz.open(path)
    pages_dict = {}

    for page_num in range(len(doc)):
        page = doc[page_num]
        direct_text = page.get_text().strip()

        if len(direct_text) >= MIN_TEXT_LENGTH_FOR_DIRECT_PDF:
            page_text = direct_text
            method = "direct"
        else:
            # Scanned page -> OCR just this page
            pix = page.get_pixmap(dpi=OCR_DPI)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            page_text = pytesseract.image_to_string(img, lang=OCR_LANG, config="--psm 6").strip()
            method = "ocr"

        # Key = page number (1-indexed, matches what a human would call "page 1")
        pages_dict[page_num + 1] = page_text

        print(f"    Page {page_num + 1} ({method}): {len(page_text)} characters")

    doc.close()

    if save_json:
        output_path = os.path.splitext(path)[0] + "_pages.json"
        # JSON keys must be strings — convert int keys before saving
        with open(output_path, "w", encoding="utf-8") as f:
            json.dump({str(k): v for k, v in pages_dict.items()}, f, indent=2, ensure_ascii=False)
        print(f"    💾 Page-by-page JSON saved to: {output_path}")

    return pages_dict


def extract_text_from_pdf(path):
    """
    Extract full text from a PDF for the combined AI summary.

    Internally, this now calls extract_pdf_pages_as_dict() so every PDF
    is processed page-by-page (and saved as JSON), then stitches the
    pages back together into one string for the AI prompt.
    """
    pages_dict = extract_pdf_pages_as_dict(path)

    # Rebuild one flat string from the page dict, with page markers,
    # so the combined AI summary can still reference page numbers.
    all_text = []
    for page_num in sorted(pages_dict.keys()):
        page_text = pages_dict[page_num]
        all_text.append(f"[Page {page_num}]\n{page_text}")

    return "\n\n".join(all_text).strip()


def extract_text_from_docx(path):
    """Extract text from a Word document, including paragraphs and tables."""
    document = docx.Document(path)
    parts = []

    for para in document.paragraphs:
        if para.text.strip():
            parts.append(para.text.strip())

    for table in document.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells)
            if row_text.strip(" |"):
                parts.append(row_text)

    return "\n".join(parts).strip()


def extract_text_from_pptx(path):
    """
    Extract text from a PowerPoint file: slide titles, body text, tables,
    and speaker notes. Slides are labeled so the AI summary can reference
    which slide content came from.
    """
    prs = Presentation(path)
    parts = []

    for slide_num, slide in enumerate(prs.slides, start=1):
        slide_parts = []

        for shape in slide.shapes:
            # Regular text boxes / titles / placeholders
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    line = "".join(run.text for run in paragraph.runs).strip()
                    if line:
                        slide_parts.append(line)

            # Tables
            if shape.has_table:
                table = shape.table
                for row in table.rows:
                    row_text = " | ".join(cell.text.strip() for cell in row.cells)
                    if row_text.strip(" |"):
                        slide_parts.append(row_text)

        # Speaker notes
        if slide.has_notes_slide:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()
            if notes_text:
                slide_parts.append(f"[Speaker notes: {notes_text}]")

        if slide_parts:
            parts.append(f"-- Slide {slide_num} --\n" + "\n".join(slide_parts))

    return "\n\n".join(parts).strip()


def extract_text(path):
    """Dispatch to the right extractor based on file extension."""
    ext = os.path.splitext(path)[1].lower()

    if ext in (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff"):
        return extract_text_from_image(path)
    elif ext == ".pdf":
        return extract_text_from_pdf(path)
    elif ext in (".docx",):
        return extract_text_from_docx(path)
    elif ext == ".pptx":
        return extract_text_from_pptx(path)
    elif ext == ".ppt":
        raise ValueError(
            f"'.ppt' (old PowerPoint format) is not supported: {path}. "
            "Please save it as .pptx and try again."
        )
    elif ext == ".doc":
        raise ValueError(
            f"'.doc' (old Word format) is not supported: {path}. "
            "Please save it as .docx and try again."
        )
    elif ext == ".txt":
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read().strip()
    else:
        raise ValueError(f"Unsupported file type: {ext} ({path})")


# ---------------------------------------------------------------------------
# AI SUMMARIZATION
# ---------------------------------------------------------------------------

def generate_ai_conclusion(file_texts):
    """
    Sends the combined extracted text from all files to Claude and asks
    for a single synthesized summary/conclusion across all of them.

    file_texts: dict of {filename: extracted_text}
    """
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise EnvironmentError(
            "ANTHROPIC_API_KEY environment variable not set. "
            "Set it before running this script (see header comments)."
        )

    client = anthropic.Anthropic(api_key=api_key)

    # Build one combined prompt, clearly labeling each source file
    combined_sections = []
    for filename, text in file_texts.items():
        if not text:
            text = "[No text could be extracted from this file]"
        combined_sections.append(f"--- FILE: {filename} ---\n{text}")

    combined_text = "\n\n".join(combined_sections)

    prompt = f"""You are analyzing multiple documents. Below is the extracted
text from each file, labeled by filename. PDF files include [Page N] markers
showing which page each chunk of text came from.

{combined_text}

Please provide:
1. A brief summary of what each file contains (1-2 sentences each)
2. A combined conclusion that synthesizes the key insights, common themes,
   or important findings across ALL the files together
3. Any notable discrepancies or contradictions between the files, if relevant

Keep the response clear and well-organized."""

    response = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=2000,
        messages=[{"role": "user", "content": prompt}],
    )

    return response.content[0].text


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def get_file_paths_from_user():
    """Prompt the user to enter file paths interactively, one per line."""
    print("Enter file paths one by one (PDF, image, .docx, or .pptx).")
    print("Press Enter on a blank line when you're done:\n")

    paths = []
    while True:
        path = input(f"File {len(paths) + 1}: ").strip().strip('"')
        if not path:
            break
        if not os.path.exists(path):
            print(f"  ⚠ File not found, skipping: {path}")
            continue
        paths.append(path)
    return paths


def main():
    # Get file paths either from command-line args or interactive input
    if len(sys.argv) > 1:
        file_paths = sys.argv[1:]
    else:
        file_paths = get_file_paths_from_user()

    if not file_paths:
        print("No files provided. Exiting.")
        return

    print(f"\n📂 Processing {len(file_paths)} file(s)...\n")

    file_texts = {}
    for path in file_paths:
        filename = os.path.basename(path)
        print(f"Reading: {filename} ...")
        try:
            text = extract_text(path)
            file_texts[filename] = text
            preview = (text[:80] + "...") if len(text) > 80 else text
            print(f"  ✓ Extracted {len(text)} characters total. Preview: {preview}\n")
        except Exception as e:
            print(f"  ✗ Failed to read {filename}: {e}\n")
            file_texts[filename] = ""

    print("🤖 Generating AI conclusion across all files...\n")
    try:
        conclusion = generate_ai_conclusion(file_texts)
    except Exception as e:
        print(f"✗ Could not generate AI summary: {e}")
        return

    print("=" * 70)
    print("FINAL AI-GENERATED CONCLUSION")
    print("=" * 70)
    print(conclusion)

    # Save output to a text file next to the first input file
    output_path = os.path.join(os.path.dirname(file_paths[0]) or ".", "ai_conclusion_output.txt")
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("FILES PROCESSED:\n")
        f.write("\n".join(file_texts.keys()))
        f.write("\n\n" + "=" * 70 + "\n")
        f.write("FINAL AI-GENERATED CONCLUSION\n")
        f.write("=" * 70 + "\n")
        f.write(conclusion)

    print(f"\n💾 Full output saved to: {output_path}")
    print("\nNote: each PDF you processed also got its own *_pages.json file")
    print("with page-by-page text, saved next to the original PDF.")


if __name__ == "__main__":
    main()
