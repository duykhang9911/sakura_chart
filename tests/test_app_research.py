import unittest
from pathlib import Path

import pandas as pd
from streamlit.testing.v1 import AppTest


class ResearchAppTests(unittest.TestCase):
    def test_visualization_and_report_tabs_use_selected_session_data(self):
        app_path = Path(__file__).resolve().parents[1] / "app.py"
        app = AppTest.from_file(str(app_path))
        app.session_state["df_raw"] = {
            "Survey": pd.DataFrame(
                {
                    "Q1": [1, 2, 3, 4],
                    "Q2": [1, 2, 3, 4],
                    "Gender": ["A", "B", "A", "B"],
                }
            )
        }
        original_data = app.session_state["df_raw"]["Survey"].copy()
        app.session_state["file_name"] = "test.xlsx"
        app.session_state["sheet_names"] = ["Survey"]
        app.run(timeout=60)

        self.assertFalse(app.exception)
        self.assertEqual(len(app.tabs), 4)
        report_tab = app.tabs[3]
        self.assertEqual(
            report_tab.get("selectbox")[0].value,
            "raw",
        )
        report_tab.get("multiselect")[0].set_value(["Q1", "Q2"]).run(
            timeout=60
        )
        app.tabs[3].get("button")[0].click().run(timeout=60)

        self.assertFalse(app.exception)
        self.assertIsNotNone(app.session_state["report_files"])
        download_labels = {
            widget.label for widget in app.tabs[3].get("download_button")
        }
        self.assertIn("Tải báo cáo Word (.docx)", download_labels)
        self.assertIn("Tải báo cáo Excel nhiều sheet (.xlsx)", download_labels)
        self.assertEqual(
            app.session_state["report_files"]["alpha"]["sample_count"],
            4,
        )
        pd.testing.assert_frame_equal(
            app.session_state["df_raw"]["Survey"], original_data
        )


if __name__ == "__main__":
    unittest.main()
