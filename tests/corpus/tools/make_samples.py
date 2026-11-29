"""Regenerates the corpus files made with open-source tools.

    python3 tests/corpus/tools/make_samples.py
    python3 tests/corpus/tools/make_samples.py features   # only the Word feature sampler

Needs python-docx, openpyxl, python-pptx and LibreOffice (soffice) installed.
The content is invented for the corpus and is released under CC0, like the
rest of this folder. Files made by Microsoft Office are added by hand; see
the README next to the manifest.
"""

import struct
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path

import docx
import openpyxl
import pptx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Cm, Pt, RGBColor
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


def png(width: int, height: int) -> bytes:
    """A small PNG with a colour gradient, made without any imaging library."""
    rows = b"".join(
        b"\x00" + b"".join(bytes((x * 255 // width, y * 255 // height, 160)) for x in range(width))
        for y in range(height)
    )

    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header) + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b"")


def add_hyperlink(paragraph, url: str, text: str) -> None:
    part = paragraph.part
    rid = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    paragraph._p.append(
        parse_xml(
            f'<w:hyperlink {nsdecls("w", "r")} r:id="{rid}"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/>'
            f'<w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>{text}</w:t></w:r></w:hyperlink>'
        )
    )


def add_field(paragraph, instruction: str, shown: str) -> None:
    paragraph._p.append(
        parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="{instruction}"><w:r><w:t>{shown}</w:t></w:r></w:fldSimple>')
    )


def make_features_docx(path: Path) -> None:
    """A Word file that uses many features at once, for the editor and the save tests."""
    document = docx.Document()
    document.core_properties.author = "Office Zero corpus"
    document.add_heading("Feature sampler", level=0)
    intro = document.add_paragraph("Formatting: ")
    intro.add_run("bold").bold = True
    intro.add_run(", ")
    intro.add_run("italic").italic = True
    intro.add_run(", ")
    intro.add_run("underlined").underline = True
    intro.add_run(", ")
    red = intro.add_run("red")
    red.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    intro.add_run(", ")
    marked = intro.add_run("highlighted")
    marked.font.highlight_color = WD_COLOR_INDEX.YELLOW
    intro.add_run(", ")
    serif = intro.add_run("Times New Roman 14 pt")
    serif.font.name = "Times New Roman"
    serif.font.size = Pt(14)
    intro.add_run(" and H")
    sub = intro.add_run("2")
    sub.font.subscript = True
    intro.add_run("O.")
    centred = document.add_paragraph("This paragraph is centred, with double line spacing.")
    centred.alignment = WD_ALIGN_PARAGRAPH.CENTER
    centred.paragraph_format.line_spacing = 2.0
    justified = document.add_paragraph(
        "This paragraph is justified and indented by two centimetres on the left. " * 3
    )
    justified.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    justified.paragraph_format.left_indent = Cm(2)
    document.add_heading("Lists", level=1)
    document.add_paragraph("First numbered item", style="List Number")
    document.add_paragraph("Second numbered item", style="List Number")
    document.add_paragraph("A bullet", style="List Bullet")
    document.add_paragraph("A nested bullet", style="List Bullet 2")
    document.add_heading("A table with merged cells", level=1)
    table = document.add_table(rows=4, cols=3)
    table.style = "Table Grid"
    for row in range(4):
        for col in range(3):
            table.cell(row, col).text = f"R{row + 1}C{col + 1}"
    table.cell(0, 0).merge(table.cell(0, 1)).text = "Merged across"
    table.cell(1, 2).merge(table.cell(2, 2)).text = "Merged down"
    document.add_heading("A picture and a link", level=1)
    with tempfile.TemporaryDirectory() as work:
        picture = Path(work) / "gradient.png"
        picture.write_bytes(png(120, 60))
        document.add_picture(str(picture), width=Cm(6))
    link = document.add_paragraph("Visit ")
    add_hyperlink(link, "https://example.com/garden", "the garden website")
    link.add_run(" for more.")
    kept = document.add_paragraph("Tracked change: ")
    kept._p.append(
        parse_xml(
            f'<w:ins {nsdecls("w")} w:id="90" w:author="Corpus" w:date="2026-01-01T00:00:00Z">'
            "<w:r><w:t>inserted text</w:t></w:r></w:ins>"
        )
    )
    kept.add_run(" and a bookmark.")
    kept._p.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="5" w:name="sampler"/>'))
    kept._p.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="5"/>'))
    document.add_page_break()
    document.add_heading("Long text", level=1)
    for number in range(1, 26):
        document.add_paragraph(
            f"Paragraph {number}. The garden will have twelve raised beds, a shed for tools, "
            "a water butt and a bench, so that people can rest and talk while they work."
        )
    landscape = document.add_section(WD_SECTION.NEW_PAGE)
    landscape.orientation = WD_ORIENT.LANDSCAPE
    landscape.page_width, landscape.page_height = landscape.page_height, landscape.page_width
    document.add_heading("A landscape section", level=1)
    document.add_paragraph("This section is landscape. The first section is portrait.")
    first = document.sections[0]
    header = first.header.paragraphs[0]
    header.text = "Feature sampler"
    footer = first.footer.paragraphs[0]
    footer.text = "Page "
    add_field(footer, " PAGE ", "1")
    footer.add_run(" of ")
    add_field(footer, " NUMPAGES ", "1")
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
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
    if sys.argv[1:] == ["features"]:
        # Only the feature sampler, leaving the older files as they are.
        make_features_docx(PYTHON / "features.docx")
        convert_with_libreoffice(PYTHON / "features.docx", "docx:MS Word 2007 XML", "features.docx")
        print("Feature samples written.")
        return
    make_features_docx(PYTHON / "features.docx")
    make_docx(PYTHON / "proposal.docx")
    make_xlsx(PYTHON / "budget.xlsx")
    make_pptx(PYTHON / "deck.pptx")
    convert_with_libreoffice(PYTHON / "proposal.docx", "docx:MS Word 2007 XML", "proposal.docx")
    convert_with_libreoffice(PYTHON / "features.docx", "docx:MS Word 2007 XML", "features.docx")
    convert_with_libreoffice(PYTHON / "budget.xlsx", "xlsx:Calc MS Excel 2007 XML", "budget.xlsx")
    convert_with_libreoffice(PYTHON / "deck.pptx", "pptx:Impress MS PowerPoint 2007 XML", "deck.pptx")
    print("Corpus samples written.")


if __name__ == "__main__":
    main()
