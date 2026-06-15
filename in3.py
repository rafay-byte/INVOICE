import os
import re
import sys
import pdfplumber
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

def fallback_name_from_filename(path):
    """Extracts fallback name from filename if no keyword match found."""
    base = os.path.basename(path)
    name, _ = os.path.splitext(base)
    if not name.lower().startswith("invoice"):  # skip invoice files
        return name
    return None

def update_invoice_with_name(doc_path, name):
    """Replace only the (To) field with extracted one and save DOCX+PDF."""
    doc = Document(doc_path)

    for para in doc.paragraphs:
        text_lower = para.text.lower().strip()
        if "(to)" in text_lower or text_lower.startswith("to"):
            for run in para.runs:
                if "(To)" in run.text:
                    run.text = re.sub(r"\(To\)\s*.*", f"(To) {name}", run.text, flags=re.I)
                elif run.text.strip().lower().startswith("to"):
                    run.text = re.sub(r"^To\s*.*", f"To {name}", run.text, flags=re.I)

    doc.save(doc_path)  # overwrite DOCX

    # Convert to PDF (overwrite in same folder)
    try:
        convert(doc_path)  # creates same-named PDF alongside DOCX
    except Exception as e:
        print(f"[PDF CONVERT ERROR] {doc_path}: {e}")

def main(root):
    for subdir, _, files in os.walk(root):
        name_found = None
        invoice_file = None

        # Find name from non-invoice PDFs
        for f in files:
            fpath = os.path.join(subdir, f)
            if f.lower().endswith(".pdf") and not f.lower().startswith("invoice"):
                name_found = extract_name_from_pdf(fpath)
                if not name_found:
                    name_found = fallback_name_from_filename(fpath)
                if name_found:
                    break

        # Find invoice DOCX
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
