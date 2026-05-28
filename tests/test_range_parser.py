import unittest

from app.range_parser import ExcelRange, parse_excel_range


class ParseExcelRangeTest(unittest.TestCase):
    def test_parse_basic_range(self):
        self.assertEqual(
            parse_excel_range("Sheet2!A1:D52"),
            ExcelRange(sheet_name="Sheet2", min_col=1, min_row=1, max_col=4, max_row=52),
        )

    def test_parse_quoted_sheet_and_absolute_refs(self):
        self.assertEqual(
            parse_excel_range("'My Sheet'!$B$2:$C$3"),
            ExcelRange(sheet_name="My Sheet", min_col=2, min_row=2, max_col=3, max_row=3),
        )

    def test_parse_single_cell(self):
        self.assertEqual(
            parse_excel_range("Summary!D4"),
            ExcelRange(sheet_name="Summary", min_col=4, min_row=4, max_col=4, max_row=4),
        )

    def test_requires_sheet_name(self):
        with self.assertRaises(ValueError):
            parse_excel_range("A1:D4")


if __name__ == "__main__":
    unittest.main()
