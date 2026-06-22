from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pypdf import PdfReader


WORKDIR = Path(__file__).resolve().parent
PDF_PATH = WORKDIR / "Resume_Yaxin_Luo.pdf"
PNG_DIR = WORKDIR / "tmp" / "pdfs"
OUT_PATH = WORKDIR / "output" / "docx" / "Resume_Yaxin_Luo_converted.docx"


def pt_to_inches(value: float) -> float:
    return value / 72.0


def remove_paragraph_spacing(document: Document) -> None:
    styles = document.styles
    normal = styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(1)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1


def add_page_image(document: Document, image_path: Path, width_in: float, height_in: float, is_first: bool) -> None:
    section = document.sections[0] if is_first else document.add_section(WD_SECTION.NEW_PAGE)
    section.page_width = Inches(width_in)
    section.page_height = Inches(height_in)
    section.top_margin = Inches(0)
    section.bottom_margin = Inches(0)
    section.left_margin = Inches(0)
    section.right_margin = Inches(0)
    section.header_distance = Inches(0)
    section.footer_distance = Inches(0)

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1
    run = paragraph.add_run()
    run.add_picture(str(image_path), width=Inches(width_in), height=Inches(height_in))


def main() -> None:
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    reader = PdfReader(str(PDF_PATH))
    document = Document()
    remove_paragraph_spacing(document)

    # python-docx starts with one empty paragraph; remove it before placing page images.
    body = document._body._element
    for child in list(body):
        if child.tag.endswith("}p"):
            body.remove(child)

    for index, page in enumerate(reader.pages, start=1):
        mediabox = page.mediabox
        width_in = pt_to_inches(float(mediabox.width))
        height_in = pt_to_inches(float(mediabox.height))
        image_path = PNG_DIR / f"source_page-{index}.png"
        add_page_image(document, image_path, width_in, height_in, index == 1)

    document.save(OUT_PATH)
    print(OUT_PATH)


if __name__ == "__main__":
    main()
