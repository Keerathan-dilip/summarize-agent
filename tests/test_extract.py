import io
import unittest

import pymupdf
from docx import Document
from openpyxl import Workbook

from app import extract_text


class ExtractTextTests(unittest.TestCase):
    def test_extracts_pdf_text(self):
        document = pymupdf.open()
        page = document.new_page()
        page.insert_text((72, 72), "Quarterly revenue increased.")
        data = document.tobytes()
        document.close()

        self.assertIn("Quarterly revenue increased.", extract_text("report.pdf", data))

    def test_extracts_docx_paragraphs_and_tables(self):
        document = Document()
        document.add_paragraph("Project status")
        table = document.add_table(rows=1, cols=2)
        table.cell(0, 0).text = "Owner"
        table.cell(0, 1).text = "Avery"
        output = io.BytesIO()
        document.save(output)

        text = extract_text("report.docx", output.getvalue())
        self.assertIn("Project status", text)
        self.assertIn("Owner | Avery", text)

    def test_extracts_xlsx_sheet_names_and_values(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Sales"
        sheet.append(["Region", "Revenue"])
        sheet.append(["West", 120])
        output = io.BytesIO()
        workbook.save(output)

        text = extract_text("report.xlsx", output.getvalue())
        self.assertIn("Sheet: Sales", text)
        self.assertIn("West | 120", text)

    def test_rejects_unsupported_extensions(self):
        with self.assertRaisesRegex(ValueError, "Upload a PDF"):
            extract_text("report.csv", b"data")

    def test_rejects_empty_pdf_text(self):
        document = pymupdf.open()
        document.new_page()
        data = document.tobytes()
        document.close()

        with self.assertRaisesRegex(ValueError, "No readable text"):
            extract_text("empty.pdf", data)

    def test_rejects_malformed_office_archive(self):
        with self.assertRaisesRegex(ValueError, "Office document could not be read"):
            extract_text("broken.docx", b"not a zip archive")


if __name__ == "__main__":
    unittest.main()
