"""Build a small workbook, report and deck. One figure in the deck is out of date."""
from pathlib import Path

import docx
import openpyxl
import pptx
from pptx.util import Inches

here = Path(__file__).parent

book = openpyxl.Workbook()
sheet = book.active
sheet.title = "Summary"
for row in [["Measure", "Value"], ["Revenue", 1_240_000], ["Growth", 0.083], ["Orders", 4200]]:
    sheet.append(row)
book.save(here / "data.xlsx")

report = docx.Document()
report.add_heading("Quarterly report", 1)
report.add_paragraph("Revenue reached $1.24m, up 8.3% on last quarter.")
report.save(here / "report.docx")

deck = pptx.Presentation()
slide = deck.slides.add_slide(deck.slide_layouts[5])
slide.shapes.title.text = "Quarter at a glance"
table = slide.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(6), Inches(1)).table
for r, row in enumerate([["Measure", "This quarter"], ["Orders", "3,900"]]):  # stale on purpose
    for c, value in enumerate(row):
        table.cell(r, c).text = value
deck.save(here / "deck.pptx")
