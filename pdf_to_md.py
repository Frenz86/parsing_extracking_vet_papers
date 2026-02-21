"""
Convert all PDFs in the pdf/ folder to Markdown files in the md/ folder.
Uses Gemini 3 Pro Preview via OpenRouter to parse PDF content into clean Markdown.
"""

import os
import glob
import base64
from dotenv import load_dotenv
from openai import OpenAI

load_dotenv(override=True)

PDF_DIR = os.path.join(os.path.dirname(__file__), "pdf")
MD_DIR = os.path.join(os.path.dirname(__file__), "md")
API_KEY = os.getenv("OPENAI_API_KEY_OP")
BASE__URL = "https://openrouter.ai/api/v1"
MODEL = "google/gemini-3-flash-preview"


SYSTEM_PROMPT = """\
You are a scientific document parser. Convert the provided PDF into clean Markdown.

RULES:
- Preserve ALL text content faithfully, do not summarize or omit anything.
- Convert tables into proper Markdown tables using | separators and --- header rows.
- Preserve headings, bold, italic formatting.
- Preserve footnotes and references.
- Do NOT add any commentary or explanation, output ONLY the Markdown content.
"""


def pdf_to_markdown(pdf_path: str) -> str:
    """Send the PDF to Gemini to convert it to Markdown."""
    client = OpenAI(
                    base_url=BASE__URL,
                    api_key=API_KEY,
                    )

    with open(pdf_path, "rb") as f:
        pdf_b64 = base64.b64encode(f.read()).decode("utf-8")

    response = client.chat.completions.create(
        model=MODEL,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": [
                    {
                        "type": "file",
                        "file": {
                            "filename": os.path.basename(pdf_path),
                            "file_data": f"data:application/pdf;base64,{pdf_b64}",
                        },
                    },
                    {
                        "type": "text",
                        "text": "Convert this scientific paper to Markdown. Preserve all content, especially tables.",
                    },
                ],
            },
        ],
        temperature=0.1,
    )

    content = response.choices[0].message.content.strip()

    # Remove wrapping ```markdown ... ``` if present
    if content.startswith("```"):
        content = content.split("\n", 1)[1]
        if content.endswith("```"):
            content = content[:-3]
        content = content.strip()

    return content


def main():
    if not API_KEY:
        print("ERROR: Set OPENAI_API_KEY_OP in the .env file")
        return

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

        print(f"[{i+1}/{len(pdf_files)}] Converting via Gemini: {filename}")
        try:
            md_text = pdf_to_markdown(pdf_path)
        except Exception as e:
            print(f"  X Error: {e}")
            continue

        with open(md_path, "w", encoding="utf-8") as f:
            f.write(md_text)

        print(f"  -> {len(md_text)} characters saved to {md_path}")

    print(f"\nDone! Markdown files saved to {MD_DIR}")


if __name__ == "__main__":
    main()
