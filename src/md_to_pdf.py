r"""
Turn a Markdown file into a print-ready PDF (used for the 1-page memo).

How: Markdown -> HTML (python-markdown) with a small print stylesheet -> PDF using Microsoft Edge in
"headless" mode (Edge is already installed on Windows, so no extra PDF library is needed).

Run:  .venv\Scripts\python src\md_to_pdf.py memo\campaign_recommendation_memo.md
"""
import subprocess
import sys
import tempfile
from pathlib import Path

import markdown

EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
CSS = """
@page { size: A4; margin: 14mm 16mm; }
body { font-family: Arial, Helvetica, sans-serif; font-size: 10pt; line-height: 1.38; color: #0b0b0b; }
h1 { font-size: 16pt; margin: 0 0 4pt; }
h2 { font-size: 11.5pt; margin: 10pt 0 3pt; color: #1f3864; border-bottom: 1px solid #d6d5d0; padding-bottom: 2pt; }
p { margin: 3pt 0; }
ul, ol { margin: 3pt 0; padding-left: 18pt; }
li { margin: 2pt 0; }
table { border-collapse: collapse; margin: 4pt 0; width: 100%; }
th, td { border: 1px solid #d6d5d0; padding: 3pt 6pt; text-align: left; }
th { background: #1f3864; color: white; }
td:not(:first-child), th:not(:first-child) { text-align: right; }
"""


def md_to_pdf(md_path: Path) -> Path:
    html_body = markdown.markdown(md_path.read_text(encoding="utf-8"), extensions=["tables"])
    html = f"<!doctype html><html><head><meta charset='utf-8'><style>{CSS}</style></head><body>{html_body}</body></html>"
    pdf_path = md_path.with_suffix(".pdf")
    with tempfile.TemporaryDirectory() as tmp:
        html_file = Path(tmp) / "page.html"
        html_file.write_text(html, encoding="utf-8")
        subprocess.run([EDGE, "--headless", "--disable-gpu", "--no-pdf-header-footer",
                        f"--print-to-pdf={pdf_path}", html_file.as_uri()], check=True, capture_output=True)
    return pdf_path


if __name__ == "__main__":
    print("saved", md_to_pdf(Path(sys.argv[1]).resolve()))
