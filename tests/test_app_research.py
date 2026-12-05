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
                    "Q3": [5, 4, 3, 2],
                    "ID": [101, 102, 103, 104],
                    "Age": [20, 25, 30, 35],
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
        clean_tab = app.tabs[1]
        next(
            widget
            for widget in clean_tab.get("multiselect")
            if widget.key == "workbook_0_questions_0"
        ).set_value(["Q1", "Q2", "Q3"]).run(timeout=60)
        clean_tab = app.tabs[1]
        next(
            widget
            for widget in clean_tab.get("number_input")
            if widget.key == "workbook_0_pair_count_0"
        ).set_value(1).run(timeout=60)
        clean_tab = app.tabs[1]
        next(
            widget
            for widget in clean_tab.get("selectbox")
            if widget.key == "workbook_0_positive_0_0"
        ).set_value("Q1").run(timeout=60)
        clean_tab = app.tabs[1]
        next(
            widget
            for widget in clean_tab.get("selectbox")
            if widget.key == "workbook_0_reverse_0_0"
        ).set_value("Q3").run(timeout=60)

        report_tab = app.tabs[3]
        self.assertEqual(
            report_tab.get("selectbox")[0].value,
            "raw",
        )
        next(
            widget
            for widget in report_tab.get("multiselect")
            if widget.key == "report_analysis_columns_raw_Survey"
        ).set_value(["Q1", "Q2"]).run(timeout=60)
        report_tab = app.tabs[3]
        next(
            widget
            for widget in report_tab.get("multiselect")
            if widget.key == "report_alpha_columns_raw_Survey"
        ).set_value(["Q1", "Q2", "Q3"]).run(timeout=60)
        report_tab = app.tabs[3]
        reverse_item_widget = next(
            widget
            for widget in report_tab.get("multiselect")
            if widget.key == "report_reverse_items_raw_Survey"
        )
        self.assertEqual(reverse_item_widget.value, ["Q3"])
        next(
            widget
            for widget in report_tab.get("button")
            if widget.label == "Tạo báo cáo nghiên cứu"
        ).click().run(timeout=60)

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
        self.assertEqual(
            app.session_state["report_files"]["alpha"]["reverse_items"],
            ["Q3"],
        )
        self.assertEqual(
            list(
                app.session_state["report_files"]["statistics"]["Biến"]
            ),
            ["Q1", "Q2"],
        )
        pd.testing.assert_frame_equal(
            app.session_state["df_raw"]["Survey"], original_data
        )


if __name__ == "__main__":
    unittest.main()
