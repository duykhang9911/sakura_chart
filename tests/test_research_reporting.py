import unittest
from io import BytesIO

import numpy as np
import pandas as pd
from docx import Document
from openpyxl import load_workbook

from sakura_chart.research_reporting import (
    build_research_reports,
    correlation_matrix,
    create_correlation_figure,
    create_demographic_figure,
    create_distribution_figure,
    cronbach_alpha,
    descriptive_statistics,
    figure_to_bytes,
)


class ResearchReportingTests(unittest.TestCase):
    def setUp(self):
        self.dataframe = pd.DataFrame(
            {
                "Q1": [1, 2, 3, 4],
                "Q2": [1, 2, 3, 4],
                "Age": [20, 25, 30, 35],
                "Gender": ["A", "B", "A", None],
            }
        )

    def test_descriptive_and_correlation_summaries_use_numeric_columns(self):
        statistics = descriptive_statistics(self.dataframe).set_index("Biến")
        pearson = correlation_matrix(self.dataframe, "pearson")
        spearman = correlation_matrix(self.dataframe, "spearman")

        self.assertEqual(list(statistics.index), ["Q1", "Q2", "Age"])
        self.assertEqual(statistics.loc["Q1", "Trung bình"], 2.5)
        self.assertAlmostEqual(pearson.loc["Q1", "Q2"], 1.0)
        self.assertAlmostEqual(spearman.loc["Q1", "Q2"], 1.0)

    def test_selected_columns_exclude_numeric_identifiers_from_summaries(self):
        statistics = descriptive_statistics(
            self.dataframe,
            columns=["Q1", "Q2"],
        ).set_index("Biến")
        correlation = correlation_matrix(
            self.dataframe,
            "pearson",
            columns=["Q1", "Q2"],
        )

        self.assertEqual(list(statistics.index), ["Q1", "Q2"])
        self.assertEqual(list(correlation.columns), ["Q1", "Q2"])
        with self.assertRaisesRegex(ValueError, "chỉ áp dụng cho biến dạng số"):
            descriptive_statistics(self.dataframe, columns=["Gender"])

    def test_cronbach_alpha_requires_two_complete_numeric_items(self):
        result = cronbach_alpha(self.dataframe, ["Q1", "Q2"])

        self.assertAlmostEqual(result["alpha"], 1.0)
        self.assertEqual(result["item_count"], 2)
        self.assertEqual(result["sample_count"], 4)
        with self.assertRaisesRegex(ValueError, "ít nhất hai"):
            cronbach_alpha(self.dataframe, ["Q1"])

    def test_cronbach_alpha_reverses_selected_item_using_declared_scale(self):
        target_alpha = 0.916
        target_unreversed = -0.059
        target_reversed = 0.939
        forward_correlation = target_alpha / (3 - 2 * target_alpha)
        corrected_denominator = 1 - 3 * target_reversed / 4
        raw_denominator = 1 - 3 * target_unreversed / 4
        item_variance_sum = 12 * forward_correlation / (
            1 / corrected_denominator + 1 / raw_denominator - 2
        )
        reverse_variance = item_variance_sum - 3
        corrected_total = item_variance_sum / corrected_denominator
        raw_total = item_variance_sum / raw_denominator
        reverse_covariance = (corrected_total - raw_total) / 12
        covariance = np.array(
            [
                [1, forward_correlation, forward_correlation, -reverse_covariance],
                [forward_correlation, 1, forward_correlation, -reverse_covariance],
                [forward_correlation, forward_correlation, 1, -reverse_covariance],
                [
                    -reverse_covariance,
                    -reverse_covariance,
                    -reverse_covariance,
                    reverse_variance,
                ],
            ]
        )
        rng = np.random.default_rng(42)
        observations = rng.normal(size=(100, 4))
        observations -= observations.mean(axis=0)
        orthogonal, _ = np.linalg.qr(observations)
        values = (
            orthogonal
            @ np.linalg.cholesky(covariance).T
            * np.sqrt(len(observations) - 1)
        )
        values *= min(1.0, 1.9 / np.max(np.abs(values)))
        reverse_dataframe = pd.DataFrame(
            3 + values,
            columns=["Q1", "Q2", "Q3", "Q4"],
        )

        forward_result = cronbach_alpha(
            reverse_dataframe,
            ["Q1", "Q2", "Q3"],
        )
        unreversed_result = cronbach_alpha(
            reverse_dataframe,
            ["Q1", "Q2", "Q3", "Q4"],
        )
        reversed_result = cronbach_alpha(
            reverse_dataframe,
            ["Q1", "Q2", "Q3", "Q4"],
            reverse_items=["Q4"],
            scale_min=1,
            scale_max=5,
        )

        self.assertAlmostEqual(forward_result["alpha"], 0.916)
        self.assertAlmostEqual(unreversed_result["alpha"], -0.059)
        self.assertAlmostEqual(reversed_result["alpha"], 0.939)
        self.assertEqual(reversed_result["reverse_items"], ["Q4"])
        with self.assertRaisesRegex(ValueError, "khai báo cận"):
            cronbach_alpha(
                reverse_dataframe,
                ["Q1", "Q2", "Q3", "Q4"],
                reverse_items=["Q4"],
            )

    def test_charts_export_png_and_svg_and_reject_empty_variables(self):
        figures = [
            create_distribution_figure(self.dataframe, "Q1"),
            create_correlation_figure(self.dataframe, "spearman"),
            create_demographic_figure(self.dataframe, "Gender", "pie"),
        ]
        try:
            png = figure_to_bytes(figures[0], "png")
            svg = figure_to_bytes(figures[1], "svg")
        finally:
            import matplotlib.pyplot as plt

            for figure in figures:
                plt.close(figure)

        self.assertTrue(png.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertIn(b"<svg", svg[:1000])
        with self.assertRaisesRegex(ValueError, "không có giá trị"):
            create_distribution_figure(
                pd.DataFrame({"value": [float("nan"), float("nan")]}), "value"
            )
        infinite_figure = create_distribution_figure(
            pd.DataFrame({"value": [1.0, 2.0, float("inf")]}), "value"
        )
        import matplotlib.pyplot as plt

        plt.close(infinite_figure)

    def test_word_and_excel_reports_include_summaries_and_chart_images(self):
        distribution = create_distribution_figure(self.dataframe, "Q1")
        demographic = create_demographic_figure(
            self.dataframe, "Gender", "bar"
        )
        try:
            word_data, excel_data = build_research_reports(
                "Nghiên cứu thử nghiệm",
                self.dataframe,
                metadata={
                    "source_name": "Dữ liệu đã làm sạch",
                    "sheet_name": "Survey",
                    "cleaning_summary": {"Số dòng trước làm sạch": 5},
                    "methodology": [
                        "Điền ô trống bằng Median trên các cột: Q1, Q2.",
                        "Lọc IQR với k = 1.5 trên các cột: Q1, Q2.",
                    ],
                },
                alpha_result=cronbach_alpha(self.dataframe, ["Q1", "Q2"]),
                figures={
                    "Phân phối": distribution,
                    "Nhân khẩu học": demographic,
                },
                columns=["Q1", "Q2"],
            )
        finally:
            import matplotlib.pyplot as plt

            plt.close(distribution)
            plt.close(demographic)

        document = Document(BytesIO(word_data))
        paragraph_text = "\n".join(paragraph.text for paragraph in document.paragraphs)
        self.assertIn("Nghiên cứu thử nghiệm", paragraph_text)
        self.assertIn("Phương pháp xử lý dữ liệu", paragraph_text)
        self.assertIn("Lọc IQR với k = 1.5", paragraph_text)
        self.assertIn("cần người nghiên cứu kiểm tra và chỉnh sửa", paragraph_text)
        self.assertIn("Nhận xét tự động", paragraph_text)
        self.assertEqual(len(document.inline_shapes), 2)

        workbook = load_workbook(BytesIO(excel_data))
        self.assertIn("Thong_ke_mo_ta", workbook.sheetnames)
        self.assertIn("Phuong_phap", workbook.sheetnames)
        self.assertIn("Tuong_quan_Pearson", workbook.sheetnames)
        self.assertIn("Tuong_quan_Spearman", workbook.sheetnames)
        self.assertIn("Cronbach_Alpha", workbook.sheetnames)
        self.assertIn("Bieu_do", workbook.sheetnames)
        self.assertEqual(
            [row[0].value for row in workbook["Thong_ke_mo_ta"].iter_rows(min_row=2)],
            ["Q1", "Q2"],
        )
        self.assertEqual(len(workbook["Bieu_do"]._images), 2)


if __name__ == "__main__":
    unittest.main()
