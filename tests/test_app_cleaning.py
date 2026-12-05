import unittest
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
from docx import Document
from streamlit.testing.v1 import AppTest

from sakura_chart.data_merge import merge_datasets


class CleaningAuditTests(unittest.TestCase):
    def test_iqr_preview_warns_about_zero_iqr_and_mode_can_include_text(self):
        row_count = 200
        data = {
            "ID": np.arange(row_count),
            "Age": np.arange(18, 18 + row_count),
        }
        question_columns = [f"Q{index}" for index in range(1, 6)]
        for column_index, column in enumerate(question_columns):
            answers = np.full(row_count, 5)
            start = column_index * 23
            answers[start : start + 40] = 4
            data[column] = answers
        comments = np.full(row_count, "Đồng ý", dtype=object)
        comments[150] = None
        data["Comment"] = comments
        integer_scale = np.tile([1, 2, 2, 2], row_count // 4).astype(float)
        integer_scale[150] = np.nan
        data["IntegerScale"] = integer_scale

        app_path = Path(__file__).resolve().parents[1] / "app.py"
        app = AppTest.from_file(str(app_path))
        app.session_state["df_raw"] = {"Survey": pd.DataFrame(data)}
        app.session_state["file_name"] = "test.xlsx"
        app.session_state["sheet_names"] = ["Survey"]
        app.run(timeout=60)

        question_widget = next(
            widget
            for widget in app.tabs[1].get("multiselect")
            if widget.key == "workbook_0_questions_0"
        )
        question_widget.set_value(question_columns).run(timeout=60)

        fill_widget = next(
            widget
            for widget in app.tabs[1].get("multiselect")
            if widget.key == "workbook_0_fill_columns_0"
        )
        self.assertNotIn("Comment", fill_widget.value)
        next(
            widget
            for widget in app.tabs[1].get("checkbox")
            if widget.key == "workbook_0_filter_outliers"
        ).set_value(True).run(timeout=60)
        iqr_widget = next(
            widget
            for widget in app.tabs[1].get("multiselect")
            if widget.key == "workbook_0_iqr_columns_0"
        )
        self.assertEqual(iqr_widget.value, question_columns)
        next(
            widget
            for widget in app.tabs[1].get("button")
            if widget.label == "Xem trước số dòng IQR sẽ loại"
        ).click().run(timeout=60)

        self.assertFalse(app.exception)
        preview_caption = next(
            widget
            for widget in app.tabs[1].get("caption")
            if "Tổng số dòng IQR dự kiến loại" in widget.value
        )
        self.assertIn("132", preview_caption.value)
        self.assertIn(
            "IQR bằng 0",
            " ".join(widget.value for widget in app.tabs[1].get("warning")),
        )

        next(
            widget
            for widget in app.tabs[1].get("radio")
            if widget.key == "workbook_0_missing_method"
        ).set_value("mode").run(timeout=60)
        fill_widget = next(
            widget
            for widget in app.tabs[1].get("multiselect")
            if widget.key == "workbook_0_fill_columns_0"
        )
        fill_widget.set_value(list(fill_widget.value) + ["Comment"]).run(
            timeout=60
        )
        next(
            widget
            for widget in app.tabs[1].get("button")
            if widget.label == "Làm sạch dữ liệu"
        ).click().run(timeout=60)

        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["last_result"]["filled_cells"], 2)
        self.assertEqual(
            app.session_state.df_clean["Survey"]["Comment"].isna().sum(),
            0,
        )

        next(
            widget
            for widget in app.tabs[1].get("radio")
            if widget.key == "workbook_0_missing_method"
        ).set_value("mean").run(timeout=60)
        fill_widget = next(
            widget
            for widget in app.tabs[1].get("multiselect")
            if widget.key == "workbook_0_fill_columns_0"
        )
        fill_widget.set_value(["IntegerScale"]).run(timeout=60)
        next(
            widget
            for widget in app.tabs[1].get("button")
            if widget.label == "Làm sạch dữ liệu"
        ).click().run(timeout=60)

        self.assertFalse(app.exception)
        warning_text = " ".join(
            widget.value for widget in app.tabs[1].get("warning")
        )
        self.assertIn("IntegerScale", warning_text)
        self.assertIn("thập phân", warning_text)
        self.assertEqual(app.session_state["last_result"]["filled_cells"], 1)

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

        question_columns = next(
            widget
            for widget in app.tabs[1].get("multiselect")
            if widget.key == "workbook_0_questions_0"
        )
        question_columns.set_value(["Q1", "Q2"]).run(timeout=30)
        next(
            widget
            for widget in app.tabs[1].get("radio")
            if widget.key == "workbook_0_missing_method"
        ).set_value("drop").run(timeout=30)
        next(
            widget
            for widget in app.tabs[1].get("checkbox")
            if widget.key == "workbook_0_detect_straightlining"
        ).set_value(True).run(timeout=30)
        next(
            widget
            for widget in app.tabs[1].get("checkbox")
            if widget.key == "workbook_0_filter_outliers"
        ).set_value(True).run(timeout=30)
        apply_button = next(
            widget
            for widget in app.tabs[1].get("button")
            if widget.label == "Làm sạch dữ liệu"
        )
        apply_button.click().run(timeout=30)

        self.assertFalse(app.exception)
        result = app.session_state["last_result"]
        sheet_result = result["by_sheet"]["Survey"]
        self.assertEqual(
            sheet_result["processing_config"]["missing_method"],
            "drop",
        )
        self.assertEqual(
            sheet_result["processing_config"]["iqr_columns"],
            ["Q1", "Q2"],
        )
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

        report_tab = app.tabs[3]
        next(
            widget
            for widget in report_tab.get("selectbox")
            if widget.key == "report_source"
        ).set_value("cleaned").run(timeout=60)
        report_tab = app.tabs[3]
        next(
            widget
            for widget in report_tab.get("multiselect")
            if widget.key == "report_analysis_columns_cleaned_Survey"
        ).set_value(["Q1"]).run(timeout=60)
        report_tab = app.tabs[3]
        next(
            widget
            for widget in report_tab.get("selectbox")
            if widget.key == "report_distribution"
        ).set_value("(Không chọn)").run(timeout=60)
        report_tab = app.tabs[3]
        next(
            widget
            for widget in report_tab.get("selectbox")
            if widget.key == "report_demographic"
        ).set_value("(Không chọn)").run(timeout=60)
        report_tab = app.tabs[3]
        next(
            widget
            for widget in report_tab.get("button")
            if widget.label == "Tạo báo cáo nghiên cứu"
        ).click().run(timeout=60)
        self.assertFalse(app.exception)
        report_document = Document(
            BytesIO(app.session_state["report_files"]["word"])
        )
        report_text = "\n".join(
            paragraph.text for paragraph in report_document.paragraphs
        )
        self.assertIn("Xóa dòng có ô trống", report_text)
        self.assertIn("Lọc IQR với k = 1.5", report_text)
        self.assertIn("cần người nghiên cứu kiểm tra và chỉnh sửa", report_text)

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
