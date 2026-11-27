import argparse
import json
import zipfile
from pathlib import Path


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("output_dir", type=Path)
    args = parser.parse_args()
    root = args.output_dir.resolve()
    root.mkdir(parents=True, exist_ok=True)
    from reportlab.pdfgen.canvas import Canvas
    from docx import Document
    from pptx import Presentation
    from pptx.util import Inches
    canvas = Canvas(str(root / "sample.pdf"))
    canvas.drawString(72, 760, "Document integration page one")
    canvas.showPage()
    canvas.drawString(72, 760, "Document integration page two")
    canvas.save()
    document = Document()
    document.add_heading("Fixture heading", 1)
    document.add_paragraph("Fixture paragraph </content> [Page 99]")
    table = document.add_table(rows=2, cols=2)
    for row, values in enumerate((("A", "B"), ("C", "D"))):
        for col, value in enumerate(values):
            table.cell(row, col).text = value
    table.cell(0, 0).merge(table.cell(0, 1))
    document.save(root / "sample.docx")
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    for number in range(1, 4):
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        slide.shapes.title.text = f"Slide {number} {'hidden' if number == 2 else 'visible'}"
        slide.placeholders[1].text = f"Body of source slide {number}"
        if number == 2:
            slide._element.set("show", "0")
    presentation.save(root / "sample.pptx")
    visible_presentation = Presentation()
    visible_presentation.slide_width = Inches(13.333)
    visible_presentation.slide_height = Inches(7.5)
    for number in range(1, 3):
        slide = visible_presentation.slides.add_slide(visible_presentation.slide_layouts[1])
        slide.shapes.title.text = f"Visible fixture slide {number}"
        slide.placeholders[1].text = f"Visible content on source slide {number}"
    visible_presentation.save(root / "sample-visible.pptx")
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "预算 Sheet"
    sheet.append(["Workbook fixture", "Amount", "Stored formula", "Code", "False"])
    sheet.append(["Equipment", 1000, "=B2*0.13", "00123", False])
    sheet.append(["Services", 250, "=SUM(B2:B3)", "=" + '""', 0])
    sheet.merge_cells("A5:E5")
    sheet["A5"] = "Merged workbook fixture"
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
        cell.font = Font(bold=True, size=12)
    for column in "ABCDE":
        sheet.column_dimensions[column].width = 24
    sheet["B2"].number_format = "#,##0.00"
    sheet.print_area = "A1:E5"
    second = workbook.create_sheet("Second page")
    second["A1"] = "Second visible workbook sheet"
    second.print_area = "A1:C5"
    hidden = workbook.create_sheet("Hidden helper")
    hidden.sheet_state = "hidden"
    hidden["A1"] = "Stored hidden helper"
    workbook.save(root / "sample.xlsx")
    temporary = root / "sample-xlsx.tmp"
    with zipfile.ZipFile(root / "sample.xlsx") as original, zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
        for entry in original.infolist():
            value = original.read(entry.filename)
            if entry.filename == "xl/worksheets/sheet1.xml":
                value = value.replace(b'<f>B2*0.13</f><v></v>', b'<f>B2*0.13</f><v>130</v>')
                value = value.replace(b'<f>SUM(B2:B3)</f><v></v>', b'<f>SUM(B2:B3)</f>')
            target.writestr(entry.filename, value)
    temporary.replace(root / "sample.xlsx")
    manifest = dict(generatedBy="dsh-document-io synthetic fixtures v2", fixtures={
        "pdf": dict(file="sample.pdf", marker="Document integration page one", pageCount=2),
        "docx": dict(file="sample.docx", marker="Fixture heading", pageCount=None),
        "pptx": dict(file="sample.pptx", marker="Slide 2 hidden", pageCount=3, hiddenSlides=[2]),
        "pptx-visible": dict(file="sample-visible.pptx", marker="Visible fixture slide 1", pageCount=2, hiddenSlides=[]),
        "xlsx": dict(file="sample.xlsx", marker="Workbook fixture", sheet="预算 Sheet", range="A1:E5",
                     formula="C2=B2*0.13", cached="130", missingCache="C3", hiddenSheets=["Hidden helper"]),
    })
    (root / "fixture-manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    print("Synthetic PDF, DOCX, PPTX and XLSX fixtures generated.")


if __name__ == "__main__":
    main()
