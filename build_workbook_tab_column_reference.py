from __future__ import annotations

from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook


WORKBOOK = "Housing Market Dashboard.xlsx"
OUTPUT = "zillow_master_workbook_tab_columns.docx"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text: str, bold: bool = False) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(9.5)


def get_sheet_columns(workbook_path: Path) -> list[tuple[str, list[str]]]:
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    result: list[tuple[str, list[str]]] = []
    for ws in wb.worksheets:
        first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        columns = [str(value) for value in first_row if value not in (None, "")]
        result.append((ws.title, columns))
    return result


def add_column_table(doc: Document, columns: list[str]) -> None:
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.autofit = False
    table.columns[0].width = Inches(0.7)
    table.columns[1].width = Inches(5.6)

    header = table.rows[0].cells
    set_cell_text(header[0], "#", bold=True)
    set_cell_text(header[1], "Column", bold=True)
    for cell in header:
        set_cell_shading(cell, "E8EEF5")

    for idx, column in enumerate(columns, start=1):
        cells = table.add_row().cells
        set_cell_text(cells[0], str(idx))
        set_cell_text(cells[1], column)

    for row in table.rows:
        row.cells[0].width = Inches(0.7)
        row.cells[1].width = Inches(5.6)


def build_doc() -> Path:
    base_dir = Path(__file__).resolve().parent
    workbook_path = base_dir / WORKBOOK
    output_path = base_dir / OUTPUT
    sheet_columns = get_sheet_columns(workbook_path)

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)

    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(10.5)
    styles["Title"].font.name = "Calibri"
    styles["Title"].font.size = Pt(22)
    styles["Heading 1"].font.name = "Calibri"
    styles["Heading 1"].font.size = Pt(14)
    styles["Heading 1"].font.color.rgb = RGBColor(31, 77, 120)

    title = doc.add_paragraph(style="Title")
    title.add_run("Master Workbook Tab Column Reference")

    subtitle = doc.add_paragraph()
    subtitle_run = subtitle.add_run(
        f"Source workbook: {WORKBOOK}\nGenerated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    )
    subtitle_run.font.size = Pt(9.5)
    subtitle_run.font.color.rgb = RGBColor(90, 90, 90)

    intro = doc.add_paragraph()
    intro.add_run(
        "This reference lists each worksheet in the current master workbook and the columns used on that tab."
    )

    for sheet_index, (sheet_name, columns) in enumerate(sheet_columns, start=1):
        if sheet_index > 1:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        heading = doc.add_heading(sheet_name, level=1)
        heading.paragraph_format.keep_with_next = True
        summary = doc.add_paragraph()
        summary.add_run(f"{len(columns)} columns").bold = True
        add_column_table(doc, columns)

    doc.save(output_path)
    return output_path


if __name__ == "__main__":
    print(build_doc())
