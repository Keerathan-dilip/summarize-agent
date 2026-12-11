import io
import shutil
import unittest

import pymupdf
from docx import Document
from openai import AuthenticationError
from openpyxl import Workbook

from app import _openai_error_detail, extract_text


class ExtractTextTests(unittest.TestCase):
    def test_extracts_pdf_text(self):
        document = pymupdf.open()
        page = document.new_page()
        page.insert_text((72, 72), "Quarterly revenue increased.")
        data = document.tobytes()
        document.close()

        self.assertIn("Quarterly revenue increased.", extract_text("report.pdf", data))

    @unittest.skipUnless(shutil.which("tesseract"), "Tesseract is required for scanned PDF OCR")
    def test_extracts_text_from_scanned_pdf(self):
        source = pymupdf.open()
        page = source.new_page(width=600, height=800)
        page.insert_text((60, 100), "Scanned report: revenue increased.", fontsize=24)
        image = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False).tobytes("png")
        scanned = pymupdf.open()
        scanned_page = scanned.new_page(width=600, height=800)
        scanned_page.insert_image(scanned_page.rect, stream=image)
        data = scanned.tobytes()
        source.close()
        scanned.close()

        self.assertIn("revenue increased", extract_text("scan.pdf", data).lower())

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

    def test_explains_invalid_openai_api_key(self):
        error = AuthenticationError.__new__(AuthenticationError)

        message = _openai_error_detail(error)

        self.assertIn("valid OpenAI API key", message)


if __name__ == "__main__":
    unittest.main()
