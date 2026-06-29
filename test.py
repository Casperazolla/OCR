import os
import re
from pypdf import PdfReader

# Folder containing PDFs
folder_path = r"C:\Users\deepi\Downloads\azolla SP"   # Change this path

for file in os.listdir(folder_path):
    if file.lower().endswith(".pdf"):
        pdf_path = os.path.join(folder_path, file)

        try:
            reader = PdfReader(pdf_path)
            text = reader.pages[0].extract_text()

            if text:
                # Get first non-empty line
                lines = [line.strip() for line in text.split("\n") if line.strip()]

                if lines:
                    new_name = lines[0]

                    # Remove invalid filename characters
                    new_name = re.sub(r'[<>:"/\\|?*]', '', new_name)

                    # Limit filename length
                    new_name = new_name[:100]

                    new_file = os.path.join(folder_path, new_name + ".pdf")

                    # Avoid duplicate filenames
                    count = 1
                    while os.path.exists(new_file):
                        new_file = os.path.join(
                            folder_path,
                            f"{new_name}_{count}.pdf"
                        )
                        count += 1

                    os.rename(pdf_path, new_file)
                    print(f"Renamed: {file} -> {os.path.basename(new_file)}")

        except Exception as e:
            print(f"Error processing {file}: {e}")

print("Done!")