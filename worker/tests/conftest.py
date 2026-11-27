from pathlib import Path
import sys
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))


@pytest.fixture
def documents(tmp_path):
    from docx import Document
    from pptx import Presentation
    from pptx.util import Inches
    root = tmp_path / "文档 日本語 spaces"
    root.mkdir()
    docx = root / "sample.docx"
    document = Document()
    document.add_heading("Fixture heading", 1)
    document.add_paragraph("Fixture paragraph </content> [Page 99] " + "😀" * 1600)
    table = document.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "A"
    table.cell(0, 1).text = "B"
    table.cell(1, 0).text = "C"
    table.cell(1, 1).text = "D"
    table.cell(0, 0).merge(table.cell(0, 1))
    document.save(docx)
    pptx = root / "sample.pptx"
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    for number in range(1, 4):
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        slide.shapes.title.text = f"Slide {number} {'hidden' if number == 2 else 'visible'}"
        slide.placeholders[1].text = f"Body of source slide {number}"
        if number == 2:
            slide._element.set("show", "0")
    presentation.save(pptx)
    return dict(root=root, docx=docx, pptx=pptx)


@pytest.fixture
def backend():
    from dsh_document_worker.backend import Backend
    return Backend()


@pytest.fixture
def config():
    return dict(maxInputBytes=100 * 1024**2, maxDocumentPages=200, maxLineChars=2000)
