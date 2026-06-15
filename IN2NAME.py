import os
import re
import sys
import pdfplumber
from PIL import Image
import pytesseract
from docx import Document
from docx2pdf import convert

# Config
ROOT_FOLDER = r"C:\PY PROJECTS\INVOICE"

# Flexible keywords
NAME_KEYWORDS = [
    "name", "pay name", "sender name", "receiver name", "account name", "account holder",
    "customer name", "client name", "beneficiary name", "payer name", "payee name",
    "person name", "company name", "full name", "holder name", "party name"
]

def extract_name_from_pdf(path):
    """Try to extract name from non-invoice PDF."""
    try:
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if not text:
                    continue
                for keyword in NAME_KEYWORDS:
                    pattern = rf"{keyword}[:\- ]+([A-Za-z0-9\- ]+)"
                    match = re.search(pattern, text, re.I)
                    if match:
                        return match.group(1).strip()
    except Exception as e:
        print(f"[PDF ERROR] {path}: {e}")
    return None

def extract_name_from_png(path):
    """Use OCR to get name from PNG."""
    try:
        img = Image.open(path)
        text = pytesseract.image_to_string(img)
        for keyword in NAME_KEYWORDS:
            pattern = rf"{keyword}[:\- ]+([A-Za-z0-9\- ]+)"
            match = re.search(pattern, text, re.I)
            if match:
                return match.group(1).strip()
    except Exception as e:
        print(f"[PNG ERROR] {path}: {e}")
    return None

def update_invoice_with_name(doc_path, name):
    """Replace the (To) field name with extracted one and save both DOCX and PDF."""
    doc = Document(doc_path)

    for para in doc.paragraphs:
        if "(To)" in para.text or para.text.strip().lower().startswith("to"):
            for run in para.runs:
                # Replace whatever comes after "To"
                run.text = re.sub(r"\(To\)\s*.*", f"(To) {name}", run.text, flags=re.I)
                run.text = re.sub(r"^To\s*.*", f"To {name}", run.text, flags=re.I)

    doc.save(doc_path)  # overwrite docx

    # Convert to PDF (overwrite in same folder)
    try:
        convert(doc_path)
    except Exception as e:
        print(f"[PDF CONVERT ERROR] {doc_path}: {e}")

def main(root):
    for subdir, _, files in os.walk(root):
        name_found = None
        invoice_file = None

        # First, find name from non-invoice files
        for f in files:
            fpath = os.path.join(subdir, f)
            if f.lower().endswith(".pdf") and not f.lower().startswith("invoice"):
                name_found = extract_name_from_pdf(fpath)
                if name_found: break
        if not name_found:
            for f in files:
                fpath = os.path.join(subdir, f)
                if f.lower().endswith(".png"):
                    name_found = extract_name_from_png(fpath)
                    if name_found: break

        # Then, find invoice doc
        for f in files:
            if f.lower().startswith("invoice") and f.lower().endswith(".docx"):
                invoice_file = os.path.join(subdir, f)
                break

        # Update invoice with extracted name
        if name_found and invoice_file:
            print(f"[UPDATE] {invoice_file} with (To) = {name_found}")
            update_invoice_with_name(invoice_file, name_found)
        elif invoice_file:
            print(f"[SKIPPED] No name found in {subdir}")
        else:
            pass

if __name__ == "__main__":
    root = ROOT_FOLDER if len(sys.argv) == 1 else sys.argv[1]
    main(root)
