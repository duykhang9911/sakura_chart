import unittest
from pathlib import Path

import pandas as pd
from streamlit.testing.v1 import AppTest

from sakura_chart.data_merge import merge_datasets


class CleaningAuditTests(unittest.TestCase):
    def test_removed_rows_are_counted_and_available_in_audit_export(self):
        app_path = Path(__file__).resolve().parents[1] / "app.py"
        app = AppTest.from_file(str(app_path))
        app.session_state["df_raw"] = {
            "Survey": pd.DataFrame(
                {
                    "ID": list("abcdefgh"),
                    "Q1": [None, 2, 1, 1, 1, 1, 1, 100],
                    "Q2": [1, 2, 2, 3, 4, 5, 6, 7],
                }
            )
        }
        app.session_state["file_name"] = "test.xlsx"
        app.session_state["sheet_names"] = ["Survey"]
        app.run(timeout=30)

        app.tabs[1].get("multiselect")[-1].set_value(["Q1", "Q2"]).run(
            timeout=30
        )
        app.tabs[1].get("radio")[0].set_value("drop").run(timeout=30)
        app.tabs[1].get("checkbox")[0].set_value(True).run(timeout=30)
        app.tabs[1].get("checkbox")[-1].set_value(True).run(timeout=30)
        app.tabs[1].get("button")[0].click().run(timeout=30)

        self.assertFalse(app.exception)
        result = app.session_state["last_result"]
        sheet_result = result["by_sheet"]["Survey"]
        self.assertEqual(result["rows_before"] - result["rows_after"], 3)
        self.assertEqual(sheet_result["bias_removed"], 1)
        self.assertEqual(result["missing_removed"], 1)
        self.assertEqual(sheet_result["outliers_removed"], 1)
        self.assertEqual(result["removed_positions"]["Survey"], [0, 1, 7])
        download_labels = {
            widget.label
            for widget in app.tabs[1].get("download_button")
        }
        self.assertIn("Tải file Excel đã làm sạch", download_labels)
        self.assertIn(
            "Tải file gốc đối chiếu (tô đỏ dòng bị loại)",
            download_labels,
        )

    def test_merge_result_shows_clean_and_source_audit_downloads(self):
        source_frames = [
            pd.DataFrame({"id": [1, 1, 2], "answer": ["a", "duplicate", "b"]}),
            pd.DataFrame({"id": [1, 3], "age": [20, 30]}),
        ]
        result = merge_datasets(
            source_frames,
            ["id", "id"],
            join_type="inner",
            source_names=["Demographics", "Survey"],
        )
        app_path = Path(__file__).resolve().parents[1] / "app.py"
        app = AppTest.from_file(str(app_path))
        app.session_state["merge_result"] = result
        app.session_state["merge_audit_sheets"] = {
            "Nguon_1": source_frames[0],
            "Nguon_2": source_frames[1],
        }
        app.session_state["merge_audit_rows"] = {
            "Nguon_1": result["source_rows_removed"][0],
            "Nguon_2": result["source_rows_removed"][1],
        }
        app.run(timeout=30)

        self.assertFalse(app.exception)
        download_labels = {
            widget.label
            for widget in app.tabs[0].get("download_button")
        }
        self.assertIn("Tải file Excel đã ghép", download_labels)
        self.assertIn(
            "Tải file nguồn đối chiếu (tô đỏ dòng bị loại)",
            download_labels,
        )


if __name__ == "__main__":
    unittest.main()
