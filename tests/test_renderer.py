import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from app.renderer import render_range_to_png


class RenderRangeToPngTest(unittest.TestCase):
    def test_renders_basic_workbook_range(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            workbook_path = temp_path / "workbook.xlsx"
            output_path = temp_path / "capture.png"

            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Sheet2"
            worksheet["A1"] = "Name"
            worksheet["B1"] = "Score"
            worksheet["A2"] = "Alice"
            worksheet["B2"] = 98
            workbook.save(workbook_path)
            workbook.close()

            result = render_range_to_png(
                workbook_path=workbook_path,
                range_text="Sheet2!A1:B2",
                output_path=output_path,
                scale=1,
                show_gridlines=True,
            )

            self.assertTrue(output_path.exists())
            self.assertEqual(result.sheet_name, "Sheet2")
            self.assertEqual(result.range_ref, "Sheet2!A1:B2")
            self.assertGreater(result.width, 0)
            self.assertGreater(result.height, 0)


if __name__ == "__main__":
    unittest.main()
