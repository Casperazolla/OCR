import os
import io
import json

import fitz  # PyMuPDF
import pytesseract
from PIL import Image
from pptx import Presentation  # python-pptx — needed for .pptx files


TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
OCR_LANG = "eng"
OCR_DPI = 300
MIN_TEXT_LENGTH_FOR_DIRECT_PDF = 30  # below this, treat page as scanned
SAVE_INDIVIDUAL_JSON = True   # save one *_pages.json per file
SAVE_COMBINED_JSON = True     # also save one JSON covering all files together

folder_path = r"C:\Users\deepi\Downloads\Reading Material-20260625"


files = os.listdir(r"C:\Users\deepi\Downloads\Reading Material-20260625")


for file in files:
    print(file)

    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


FILE_PATHS = [
    r"C:\Users\deepi\Downloads\Reading Material-20260625\6th ECONOMIC IMPACT OF BRITISH RULE IN INDIA.pdf",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Basic Characteristics of India as a Developing Economy.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Comparison of Indian Economy with Developed Countries.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Demographic Transition.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Developed and Developing Economy – Meaning  Concept.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Economic planning in India.pdf",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Factors Determining Economic Development in India.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Features of Indian population.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Finance Commmision.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\FISCAL FEDERALISM IN INDIA.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\INFLATION.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Issues pertaining to Education In India.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\New Economic reforms.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Overview of the Size and Growth of World.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Plan Models used in Indian Planning.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Planning Commission.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Poverty and inequality in India.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Rationale behind Economic reforms in India.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Presentation1.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Reform from mixed economy to capitalist economy.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Role of Fiscal Policy in India.pptx",
    r"C:\Users\deepi\Downloads\Reading Material-20260625\Unemployment.pptx",
]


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


def extract_pptx_slides_as_dict(pptx_path):
    
    prs = Presentation(pptx_path)
    slides_dict = {}

    print(f"  {len(prs.slides)} slide(s) found. Processing...")

    for slide_num, slide in enumerate(prs.slides, start=1):
        slide_parts = []

        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    line = "".join(run.text for run in paragraph.runs).strip()
                    if line:
                        slide_parts.append(line)

            if shape.has_table:
                table = shape.table
                for row in table.rows:
                    row_text = " | ".join(cell.text.strip() for cell in row.cells)
                    if row_text.strip(" |"):
                        slide_parts.append(row_text)

        if slide.has_notes_slide:
            notes_text = slide.notes_slide.notes_text_frame.text.strip()
            if notes_text:
                slide_parts.append(f"[Speaker notes: {notes_text}]")

        slide_text = "\n".join(slide_parts).strip()
        slides_dict[slide_num] = slide_text

        preview = (slide_text[:60] + "...") if len(slide_text) > 60 else slide_text
        print(f"    Slide {slide_num} — {len(slide_text)} chars — {preview}")

    return slides_dict


def extract_pages_as_dict(file_path):
    """Dispatch to the right page/slide extractor based on file extension."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        return extract_pdf_pages_as_dict(file_path)
    elif ext == ".pptx":
        return extract_pptx_slides_as_dict(file_path)
    else:
        raise ValueError(f"Unsupported file type: {ext}")

#this project belongs to deepika
def main():
    file_paths = [p for p in FILE_PATHS if p.strip()]  # ignore any blank entries

    if not file_paths:
        print("FILE_PATHS list is empty. Add file paths at the top of the script.")
        return

    # Validate paths before processing — now accepts .pdf AND .pptx
    valid_paths = []
    for path in file_paths:
        if not os.path.exists(path):
            print(f"  ⚠ File not found, skipping: {path}")
            continue
        ext = os.path.splitext(path)[1].lower()
        if ext not in (".pdf", ".pptx"):
            print(f"  ⚠ Unsupported file type ({ext}), skipping: {path}")
            continue
        valid_paths.append(path)

    if not valid_paths:
        print("No valid PDF/PPTX files found. Check the paths in FILE_PATHS.")
        return

    print(f"\n📂 Processing {len(valid_paths)} file(s)...\n")

    all_files_pages = {}  # {filename: {page_num: page_text}}

    for file_path in valid_paths:
        filename = os.path.basename(file_path)
        print(f"Reading: {filename}")

        try:
            pages_dict = extract_pages_as_dict(file_path)
            all_files_pages[filename] = pages_dict

            if SAVE_INDIVIDUAL_JSON:
                output_path = os.path.splitext(file_path)[0] + "_pages.json"
                with open(output_path, "w", encoding="utf-8") as f:
                    json.dump(
                        {str(k): v for k, v in pages_dict.items()},
                        f, indent=2, ensure_ascii=False
                    )
                print(f"  💾 Saved: {output_path}")

            print(f"  ✓ Done — {len(pages_dict)} page(s)/slide(s) extracted from {filename}\n")

        except Exception as e:
            print(f"  ✗ Failed to process {filename}: {e}\n")
            all_files_pages[filename] = {}

    # Save one combined JSON covering every file processed in this run
    if SAVE_COMBINED_JSON:
        combined_output_path = os.path.join(
            os.path.dirname(valid_paths[0]) or ".", "all_files_pages_combined.json"
        )
        combined_serializable = {
            filename: {str(k): v for k, v in pages.items()}
            for filename, pages in all_files_pages.items()
        }
        with open(combined_output_path, "w", encoding="utf-8") as f:
            json.dump(combined_serializable, f, indent=2, ensure_ascii=False)
        print(f"💾 Combined JSON (all files) saved to: {combined_output_path}")

    total_pages = sum(len(p) for p in all_files_pages.values())
    print(f"\n✓ All done. {len(valid_paths)} file(s), {total_pages} total page(s)/slide(s) processed.")


if __name__ == "__main__":
    main()