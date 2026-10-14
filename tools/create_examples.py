"""Build synthetic examples for the application; no personal data is used."""
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

root = Path(__file__).resolve().parents[1] / "examples"
root.mkdir(exist_ok=True)
doc = Document()
section = doc.sections[0]
section.page_width, section.page_height = Inches(8.5), Inches(11)
section.top_margin = section.bottom_margin = Inches(0.85)
section.left_margin = section.right_margin = Inches(0.85)
for name in ("Normal", "Title", "Heading 1", "Header", "Footer"):
    style = doc.styles[name]
    style.font.name = "Calibri"
    style.font.color.rgb = RGBColor(0, 0, 0)
doc.styles["Normal"].font.size = Pt(12)
doc.styles["Normal"].paragraph_format.space_after = Pt(10)
doc.styles["Title"].font.size = Pt(25)
doc.styles["Title"].paragraph_format.space_after = Pt(18)
for border in doc.styles["Title"].element.findall(".//" + qn("w:pBdr")):
    border.getparent().remove(border)
header = section.header.paragraphs[0]
header.text = "{{Организация}}"
header.style = doc.styles["Header"]
doc.add_paragraph("Справка об участии", "Title")
doc.add_paragraph("Учебный пример заполнения документа по данным Excel.")
p = doc.add_paragraph("Подтверждаем, что ")
p.add_run("{{Ф").bold = True
p.add_run("ИО}}").bold = True
p.add_run(" принял(а) участие в мероприятии «{{Мероприятие}}».")
table = doc.add_table(rows=1, cols=2)
table.autofit = False
table.columns[0].width, table.columns[1].width = Inches(2.0), Inches(4.7)
table.rows[0].cells[0].text, table.rows[0].cells[1].text = "Параметр", "Значение"
for label in ("Направление", "Группа", "Дата"):
    cells = table.add_row().cells
    cells[0].text, cells[1].text = label, "{{" + label + "}}"
properties = table._tbl.tblPr
borders = OxmlElement("w:tblBorders")
for name in ("top", "left", "bottom", "right", "insideH", "insideV"):
    node = OxmlElement("w:" + name)
    for key, val in (("val", "single"), ("sz", "6"), ("color", "D9D9D9")):
        node.set(qn("w:" + key), val)
    borders.append(node)
properties.append(borders)
for i, row in enumerate(table.rows):
    for j, cell in enumerate(row.cells):
        cell.width = Inches(2.0 if j == 0 else 4.7)
        cell.vertical_alignment = 1
        for p in cell.paragraphs:
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(8)
            for run in p.runs:
                run.font.size = Pt(11)
                run.bold = i == 0
        margins = OxmlElement("w:tcMar")
        for side in ("left", "right", "top", "bottom"):
            margin = OxmlElement("w:" + side)
            margin.set(qn("w:w"), "110")
            margin.set(qn("w:type"), "dxa")
            margins.append(margin)
        cell._tc.get_or_add_tcPr().append(margins)
        if i == 0:
            shade = OxmlElement("w:shd")
            shade.set(qn("w:fill"), "E8EEF5")
            cell._tc.get_or_add_tcPr().append(shade)
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(15)
p.add_run("Дата формирования: {{Дата сегодня}}")
footer = section.footer.paragraphs[0]
footer.text = "Учебный пример · Документ {{№}}"
doc.save(root / "Шаблон.docx")

book = Workbook()
sheet = book.active
sheet.title = "Участники"
sheet.append(["ФИО", "Группа", "Направление", "Дата", "Мероприятие", "Организация"])
sheet.append(["Иванов Иван Иванович", "А-01", "Автоматизация", datetime(2026, 10, 14), "Практикум по автоматизации", "Учебный центр — пример"])
sheet.append(["Петрова Анна Сергеевна", "Б-02", "Электротехника", datetime(2026, 10, 14), "Практикум по электротехнике", "Учебный центр — пример"])
for cell in sheet[1]:
    cell.font = Font(name="Calibri", bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor="2165CC")
for row in sheet.iter_rows(min_row=2):
    for cell in row:
        cell.font = Font(name="Calibri", size=11)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    row[3].number_format = "dd.mm.yyyy"
for col, width in zip("ABCDEF", [30, 14, 22, 16, 40, 34]):
    sheet.column_dimensions[col].width = width
sheet.freeze_panes = "A2"
sheet.auto_filter.ref = sheet.dimensions
sheet.row_dimensions[1].height = 26
sheet.row_dimensions[2].height = sheet.row_dimensions[3].height = 32
book.save(root / "Данные.xlsx")
book.close()
print("Examples created")
