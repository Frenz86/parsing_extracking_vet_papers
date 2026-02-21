"""
Convert all PDFs in the pdf/ folder to Markdown files in the md/ folder.
"""

import os
import glob
import pymupdf4llm

PDF_DIR = os.path.join(os.path.dirname(__file__), "pdf")
MD_DIR = os.path.join(os.path.dirname(__file__), "md")


def pdf_to_markdown(pdf_path: str, md_dir: str) -> str:
    """Convert a PDF to Markdown with preserved tables and save the .md file."""
    md_text = pymupdf4llm.to_markdown(pdf_path)

    basename = os.path.splitext(os.path.basename(pdf_path))[0]
    md_path = os.path.join(md_dir, f"{basename}.md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md_text)

    return md_text


def main():
    os.makedirs(MD_DIR, exist_ok=True)

    pdf_files = sorted(glob.glob(os.path.join(PDF_DIR, "*.pdf")))
    if not pdf_files:
        print(f"No PDFs found in {PDF_DIR}")
        return

    print(f"Found {len(pdf_files)} PDFs to convert\n")

    for i, pdf_path in enumerate(pdf_files):
        filename = os.path.basename(pdf_path)
        name_no_ext = os.path.splitext(filename)[0]
        md_path = os.path.join(MD_DIR, f"{name_no_ext}.md")

        if os.path.exists(md_path):
            print(f"[{i+1}/{len(pdf_files)}] Already exists, skipping: {md_path}")
            continue

        print(f"[{i+1}/{len(pdf_files)}] Converting: {filename}")
        md_text = pdf_to_markdown(pdf_path, MD_DIR)
        print(f"  -> {len(md_text)} characters saved to {md_path}")

    print(f"\nDone! Markdown files saved to {MD_DIR}")


if __name__ == "__main__":
    main()
