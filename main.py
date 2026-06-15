import csv
import json
import docx
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import RGBColor
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE


doc = Document()

with open('config.json', 'r', encoding="utf-8") as file:
  config = json.load(file)

first_name = config.get("first_name")
middle_name = config.get("middle_name")
last_name = config.get("last_name")
position = config.get("position")
doc_title = config.get("doc_title")
doc_name = config.get("doc_name")

with open('tabl.csv', 'r', encoding="utf-8") as f:
  reader = csv.reader(f, delimiter=',')
  data = list(reader)
  row_count = sum(1 for line in f)

rows = row_count + 1
cols = 4

title = doc.add_heading(doc_title, level=1)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
title.style.font.size = Pt(16)
title.style.font.color.rgb = RGBColor(0,0,0)

rows = len(data) + 1
cols = len(data[0]) + 1
table = doc.add_table(rows=rows, cols=cols)
table.style = 'Table Grid'
table.cell(0,0).merge(table.cell(0,3))


table.cell(0, 0).text = "Протокол"
table.cell(0,0).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

table.cell(1, 0).text = "№"

for i, row in enumerate(table.rows[2:], start=1):
    cell = row.cells[0]
    cell.text = str(i)

start_row = 0
start_col = 0
for row_idx, row_data in enumerate(data, start=1):
    if row_idx > start_row:
        for col_idx, cell_value in enumerate(row_data, start=1):
            if col_idx > start_col:
                table.cell(row_idx, col_idx).text = cell_value

def bold_row(row):
    for cell in row.cells:
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.font.bold = True

bold_row(table.rows[0])
bold_row(table.rows[1])

doc.add_paragraph()

name = last_name + ' ' + first_name[0] + '. ' + middle_name[0] + '. '


signature = doc.add_paragraph('Обучение провел')
signature.add_run(" " + position + name).bold = True
signature.add_run(" _________(Подпись)")
signature.style.font.size = Pt(14)
signature.style.font.name = 'Calibri'


doc.save(doc_name)