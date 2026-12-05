import unittest
from io import BytesIO

import pandas as pd
from openpyxl import load_workbook

from sakura_chart.excel_export import to_excel_bytes


class ExcelExportTests(unittest.TestCase):
    def test_highlights_removed_rows_without_changing_values(self):
        source = pd.DataFrame({"id": [1, 2], "answer": ["keep", "remove"]})

        workbook_bytes = to_excel_bytes(
            {"Survey": source},
            highlighted_rows={"Survey": [1]},
        )
        worksheet = load_workbook(BytesIO(workbook_bytes), data_only=True)["Survey"]

        self.assertEqual(worksheet["A3"].value, 2)
        self.assertEqual(worksheet["B3"].value, "remove")
        self.assertEqual(worksheet["A2"].fill.fgColor.rgb, "00000000")
        self.assertEqual(worksheet["A3"].fill.fgColor.rgb, "FFFFC7CE")
        self.assertEqual(worksheet["B3"].fill.fgColor.rgb, "FFFFC7CE")

    def test_rejects_highlight_positions_outside_the_source_sheet(self):
        with self.assertRaises(ValueError):
            to_excel_bytes(
                {"Survey": pd.DataFrame({"id": [1]})},
                highlighted_rows={"Survey": [1]},
            )


if __name__ == "__main__":
    unittest.main()
