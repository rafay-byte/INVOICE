import os
import sys

# ---------- CONFIG ----------
ROOT_FOLDER = r"C:\PY PROJECTS\INVOICE"  # <- change this
TITLE = "Online Science Publishing Group Pte. Ltd"
ADDRESS = "68 Circular Road, #02-01, Singapore 049422"
# ----------------------------

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def is_invoice_file(name: str) -> bool:
    n = name.strip().lower()
    return n.startswith("invoice") and (n.endswith(".docx") or n.endswith(".doc"))

def clear_header(hdr):
    """Remove EVERYTHING in a header (paragraphs, tables, images)."""
    hdr_elm = hdr._element
    for child in list(hdr_elm):
        hdr_elm.remove(child)

def add_header_content(hdr):
    """Add the two-line purple header, centered."""
    p = hdr.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    r1 = p.add_run(TITLE)
    r1.font.bold = True
    r1.font.size = Pt(22)
    r1.font.color.rgb = RGBColor(102, 0, 204)  # purple

    p.add_run("\n")

    r2 = p.add_run(ADDRESS)
    r2.font.size = Pt(12)
    r2.font.color.rgb = RGBColor(102, 0, 204)

def update_docx_headers(path: str):
    doc = Document(path)

    for section in doc.sections:
        # Make sure first-page/even-page aren’t “different” (so all 3 look the same)
        try:
            section.different_first_page_header_footer = False
        except Exception:
            pass  # property may not exist in some python-docx versions

        for hdr in (section.header,
                    getattr(section, "first_page_header", section.header),
                    getattr(section, "even_page_header", section.header)):
            clear_header(hdr)
            add_header_content(hdr)

    doc.save(path)

def convert_doc_to_docx_with_word(doc_path: str) -> str:
    """Uses installed Microsoft Word to convert .doc -> .docx"""
    import win32com.client as win32
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    try:
        doc = word.Documents.Open(doc_path)
        new_path = os.path.splitext(doc_path)[0] + ".docx"
        wdFormatXMLDocument = 12
        doc.SaveAs(new_path, FileFormat=wdFormatXMLDocument)
        doc.Close(False)
        # delete original .doc after saving
        os.remove(doc_path)
        return new_path
    finally:
        word.Quit()


def main(root: str):
    converted_count = 0
    edited_count = 0
    skipped = []

    # Try to import win32 once (only needed for .doc)
    try:
        import win32com.client  # noqa: F401
        have_win32 = True
    except Exception:
        have_win32 = False

    for subdir, _, files in os.walk(root):
        for name in files:
            if not is_invoice_file(name):
                continue

            fpath = os.path.join(subdir, name)

            # Handle .doc by converting if possible
            if fpath.lower().endswith(".doc"):
                if not have_win32:
                    skipped.append((fpath, "Needs Word/pywin32 to convert .doc"))
                    continue
                try:
                    print(f"[CONVERT] {fpath}")
                    fpath = convert_doc_to_docx_with_word(fpath)
                    converted_count += 1
                except Exception as e:
                    skipped.append((fpath, f"Convert failed: {e}"))
                    continue

            try:
                print(f"[EDIT] {fpath}")
                update_docx_headers(fpath)
                edited_count += 1
            except Exception as e:
                skipped.append((fpath, f"Edit failed: {e}"))

    print("\n--- SUMMARY ---")
    print(f"Edited headers : {edited_count}")
    print(f"Converted .doc : {converted_count}")
    if skipped:
        print("Skipped:")
        for f, reason in skipped:
            print(f" - {f} -> {reason}")

if __name__ == "__main__":
    root = ROOT_FOLDER if len(sys.argv) == 1 else sys.argv[1]
    main(root)
