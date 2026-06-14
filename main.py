"""
DOCX Generator - Create dynamic Word documents.
"""
from docx import Document
from docx.shared import Inches
import datetime

class DOCXGenerator:
    def __init__(self):
        self.doc = Document()

    def add_title(self, text: str):
        self.doc.add_heading(text, 0)

    def add_heading(self, text: str, level: int = 1):
        self.doc.add_heading(text, level)

    def add_paragraph(self, text: str):
        self.doc.add_paragraph(text)

    def add_table(self, headers: list, rows: list):
        table = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        table.style = "LightShading-Accent1"
        for i, h in enumerate(headers):
            table.rows[0].cells[i].text = h
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                table.rows[ri + 1].cells[ci].text = str(val)

    def save(self, output: str = "report.docx"):
        self.doc.save(output)
        print(f"Document saved: {output}")

if __name__ == "__main__":
    g = DOCXGenerator()
    g.add_title("Automated Report")
    g.add_heading(f"Generated: {datetime.datetime.now():%Y-%m-%d %H:%M}", 2)
    g.add_paragraph("This report was auto-generated.")
    g.add_table(["ID", "Name", "Value"], [["1", "Sample", "42"]])
    g.save()
