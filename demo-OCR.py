

r"""import pytesseract
from pdf2image import convert_from_path

pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

Doc = file.open(r"C:\Users\deepi\Downloads\Economic planning in India.pdf")
text = pytesseract.file_to_string(Doc)
print(text)"""


import os

folder_path = r"C:\Users\deepi\Downloads\Reading Material-20260625"

# Read the folder
files = os.listdir(r"C:\Users\deepi\Downloads\Reading Material-20260625")

# Print each file/folder name
for file in files:
    print(file)