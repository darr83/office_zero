"""Regenerates the corpus files made with open-source tools.

    python3 tests/corpus/tools/make_samples.py

Needs python-docx, openpyxl, python-pptx and LibreOffice (soffice) installed.
The content is invented for the corpus and is released under CC0, like the
rest of this folder. Files made by Microsoft Office are added by hand; see
the README next to the manifest.
"""

import subprocess
import tempfile
from pathlib import Path

import docx
import openpyxl
import pptx
from docx.shared import Pt
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font
from pptx.util import Inches

CORPUS = Path(__file__).resolve().parent.parent
PYTHON = CORPUS / "python"
LIBREOFFICE = CORPUS / "libreoffice"


def make_docx(path: Path) -> None:
    document = docx.Document()
    document.core_properties.author = "Office Zero corpus"
    document.add_heading("Riverside Community Garden", level=0)
    document.add_paragraph("Project proposal for the residents' association")
    document.add_heading("1. Summary", level=1)
    paragraph = document.add_paragraph("We propose turning the unused lawn into a ")
    run = paragraph.add_run("shared vegetable garden")
    run.bold = True
    run.font.size = Pt(12)
    paragraph.add_run(" with twelve raised beds. Unicode check: café, naïve, 日本語, emoji 🌱.")
    document.add_paragraph("Fresh food grown close to home", style="List Bullet")
    document.add_paragraph("A reason for neighbours to meet", style="List Bullet")
    table = document.add_table(rows=3, cols=3)
    table.style = "Table Grid"
    for row_index, row in enumerate([("Item", "Cost", "When"), ("Beds", "£480", "March"), ("Shed", "£350", "April")]):
        for col_index, value in enumerate(row):
            table.cell(row_index, col_index).text = value
    document.add_page_break()
    document.add_heading("2. Timeline", level=1)
    document.add_paragraph("Work starts in March.")
    section = document.sections[0]
    section.header.paragraphs[0].text = "Riverside Community Garden"
    section.footer.paragraphs[0].text = "Draft"
    document.save(path)


def make_xlsx(path: Path) -> None:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Budget"
    sheet.append(["Category", "Planned", "Spent", "Left"])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    rows = [("Rent", 950, 950), ("Food", 420, 388.4), ("Travel", 160, 171.25), ("Energy", 140, 132.9)]
    for index, (name, planned, spent) in enumerate(rows, start=2):
        sheet.append([name, planned, spent, f"=B{index}-C{index}"])
    sheet.append(["Total", "=SUM(B2:B5)", "=SUM(C2:C5)", "=SUM(D2:D5)"])
    sheet.column_dimensions["A"].width = 18
    sheet.freeze_panes = "A2"
    for column in "BCD":
        for row in range(2, 7):
            sheet[f"{column}{row}"].number_format = '"£"#,##0.00'
    chart = BarChart()
    chart.title = "Spent by category"
    chart.add_data(Reference(sheet, min_col=3, min_row=1, max_row=5), titles_from_data=True)
    chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=5))
    sheet.add_chart(chart, "F2")
    notes = workbook.create_sheet("Notes")
    notes["A1"] = "Unicode check: café, 日本語, 🌱"
    notes.merge_cells("A3:C3")
    notes["A3"] = "Merged cell"
    workbook.defined_names["TotalSpent"] = openpyxl.workbook.defined_name.DefinedName("TotalSpent", attr_text="Budget!$C$6")
    workbook.save(path)


def make_pptx(path: Path) -> None:
    presentation = pptx.Presentation()
    title = presentation.slides.add_slide(presentation.slide_layouts[0])
    title.shapes.title.text = "Riverside Community Garden"
    title.placeholders[1].text = "Why a community garden?"
    bullets = presentation.slides.add_slide(presentation.slide_layouts[1])
    bullets.shapes.title.text = "Three reasons"
    frame = bullets.placeholders[1].text_frame
    frame.text = "Fresh food grown close to home"
    frame.add_paragraph().text = "A reason for neighbours to meet"
    frame.add_paragraph().text = "Better use of a lawn nobody uses"
    bullets.notes_slide.notes_text_frame.text = "Speaker notes survive a round trip."
    blank = presentation.slides.add_slide(presentation.slide_layouts[6])
    blank.shapes.add_shape(1, Inches(1), Inches(1), Inches(3), Inches(2)).text = "A shape"
    table = blank.shapes.add_table(2, 2, Inches(5), Inches(1), Inches(4), Inches(1.5)).table
    table.cell(0, 0).text = "Beds"
    table.cell(0, 1).text = "12"
    presentation.save(path)


def convert_with_libreoffice(source: Path, target_format: str, name: str) -> None:
    """Opens a file in LibreOffice and saves it again, so LibreOffice is the producer."""
    with tempfile.TemporaryDirectory() as work:
        subprocess.run(
            ["soffice", "--headless", "--convert-to", target_format, "--outdir", work, str(source)],
            check=True,
            capture_output=True,
            timeout=180,
        )
        produced = next(Path(work).iterdir())
        (LIBREOFFICE / name).write_bytes(produced.read_bytes())


def main() -> None:
    PYTHON.mkdir(exist_ok=True)
    LIBREOFFICE.mkdir(exist_ok=True)
    make_docx(PYTHON / "proposal.docx")
    make_xlsx(PYTHON / "budget.xlsx")
    make_pptx(PYTHON / "deck.pptx")
    convert_with_libreoffice(PYTHON / "proposal.docx", "docx:MS Word 2007 XML", "proposal.docx")
    convert_with_libreoffice(PYTHON / "budget.xlsx", "xlsx:Calc MS Excel 2007 XML", "budget.xlsx")
    convert_with_libreoffice(PYTHON / "deck.pptx", "pptx:Impress MS PowerPoint 2007 XML", "deck.pptx")
    print("Corpus samples written.")


if __name__ == "__main__":
    main()
