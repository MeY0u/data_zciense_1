"""Turn docs/report.md into docs/report.docx, with the graphs and hebrew right to left."""

from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

REPORT_FILE = Path("docs/report.md")
DOC_FILE = Path("docs/report.docx")
FONT_NAME = "Arial"
FONT_SIZE = 11

def set_rtl(paragraph):
    # word needs the bidi flag on the paragraph and the rtl flag on every run
    bidi = OxmlElement("w:bidi")
    paragraph.paragraph_format.element.get_or_add_pPr().append(bidi)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in paragraph.runs:
        rtl = OxmlElement("w:rtl")
        run._element.get_or_add_rPr().append(rtl)

def add_text(document, text, bold=False):
    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE)
    # same font for the hebrew letters
    run._element.get_or_add_rPr().rFonts.set(qn("w:cs"), FONT_NAME)
    set_rtl(paragraph)

def add_image(document, image_path):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.add_run().add_picture(str(image_path), width=Inches(6))

def main():
    document = Document()
    for line in REPORT_FILE.read_text(encoding="utf-8").split("\n"):
        line = line.strip()
        if line == "":
            continue
        if line.startswith("!["):
            # an image line looks like ![](images/name.png)
            name = line[line.find("(") + 1:line.find(")")]
            add_image(document, REPORT_FILE.parent / name)
        elif line.startswith("#"):
            add_text(document, line, bold=True)
        else:
            add_text(document, line)
    document.save(DOC_FILE)
    print(f"saved: {DOC_FILE}")

if (__name__ == "__main__"):
    main()
