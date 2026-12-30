import os
import tempfile
import unittest

import pandas as pd
from docx import Document

from app import ExcelConverter


class ConverterTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.sheets = {
            "Sales & <Orders>": pd.DataFrame({
                "Product": ["Tea & Coffee", "Bread <Large>"],
                "Quantity": [3, 5],
            }),
            "Empty sheet": pd.DataFrame(),
        }

    def test_excel_workbook_can_be_read_with_multiple_sheets(self):
        path = os.path.join(self.temp_dir.name, "sample.xlsx")
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for name, frame in self.sheets.items():
                frame.to_excel(writer, sheet_name=name[:31], index=False)
        loaded = pd.read_excel(path, sheet_name=None, dtype=object)
        self.assertEqual(len(loaded), 2)
        self.assertIn("Sales & <Orders>", loaded)

    def test_pdf_conversion_creates_valid_pdf(self):
        output = os.path.join(self.temp_dir.name, "sample.pdf")
        converter = ExcelConverter.__new__(ExcelConverter)
        converter._to_pdf(self.sheets, output)
        self.assertTrue(os.path.isfile(output))
        with open(output, "rb") as file:
            self.assertTrue(file.read(5).startswith(b"%PDF-"))

    def test_word_conversion_creates_readable_docx(self):
        output = os.path.join(self.temp_dir.name, "sample.docx")
        converter = ExcelConverter.__new__(ExcelConverter)
        converter._to_docx(self.sheets, output)
        self.assertTrue(os.path.isfile(output))
        document = Document(output)
        self.assertTrue(any("Sales & <Orders>" in p.text for p in document.paragraphs))
        self.assertGreaterEqual(len(document.tables), 1)


if __name__ == "__main__":
    unittest.main()
