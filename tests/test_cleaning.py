import unittest

import numpy as np
import pandas as pd

from sakura_chart.cleaning import (
    _has_repeated_pattern,
    fill_missing,
    fractional_imputation_columns,
    remove_outliers_iqr,
    remove_response_bias,
    summarize_iqr_outliers,
)


class CleaningHelpersTests(unittest.TestCase):
    def test_fill_missing_only_changes_selected_columns_and_preserves_input(self):
        source = pd.DataFrame(
            {"score": [1, None, 3], "label": ["a", None, "a"]}
        )

        updated, skipped = fill_missing(source, "mode", columns=["score"])

        self.assertEqual(updated["score"].tolist(), [1.0, 1.0, 3.0])
        self.assertTrue(pd.isna(updated.loc[1, "label"]))
        self.assertEqual(skipped, [])
        self.assertTrue(pd.isna(source.loc[1, "score"]))

        updated, _ = fill_missing(source, "mode", columns=["label"])
        self.assertEqual(updated["label"].tolist(), ["a", "a", "a"])
        self.assertTrue(pd.isna(updated.loc[1, "score"]))

    def test_drop_and_fractional_imputation_respect_selected_columns(self):
        source = pd.DataFrame(
            {
                "Likert": pd.Series([1, 2, 2, None], dtype="Int64"),
                "Other": [1, None, 3, None],
            }
        )
        self.assertEqual(
            fractional_imputation_columns(source, "mean", ["Likert"]),
            ["Likert"],
        )
        self.assertEqual(
            fractional_imputation_columns(source, "median", ["Likert"]),
            [],
        )

        dropped, _ = fill_missing(source, "drop", columns=["Other"])
        self.assertEqual(len(dropped), 2)
        unchanged, _ = fill_missing(source, "drop", columns=[])
        self.assertEqual(len(unchanged), len(source))

    def test_iqr_preview_limits_filtering_to_selected_question_columns(self):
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
        source = pd.DataFrame(data)

        preview = summarize_iqr_outliers(source, columns=question_columns)
        cleaned, removed = remove_outliers_iqr(
            source, columns=question_columns
        )

        self.assertEqual(preview["rows_to_remove"], 132)
        self.assertEqual(preview["zero_iqr_columns"], question_columns)
        self.assertEqual(removed, 132)
        self.assertEqual(len(cleaned), 68)
        self.assertEqual(cleaned["ID"].min(), 132)

    def test_iqr_default_keeps_existing_all_numeric_behavior(self):
        source = pd.DataFrame(
            {"score": [1, 2, 3, 4], "label": ["a", "b", "c", "d"]}
        )

        cleaned, removed = remove_outliers_iqr(source)

        self.assertEqual(removed, 0)
        pd.testing.assert_frame_equal(cleaned, source)

    def test_response_screening_retains_high_matching_answer_rule(self):
        source = pd.DataFrame(
            {
                "Positive": [4, 5, 3, 1, 1],
                "Reverse": [4, 5, 3, 1, 2],
            }
        )

        retained, counts = remove_response_bias(
            source,
            ["Positive", "Reverse"],
            reverse_pairs=[("Positive", "Reverse")],
            detect_straightlining=False,
            detect_patterns=False,
        )

        self.assertEqual(counts["reverse_conflict"], 2)
        self.assertEqual(len(retained), 3)
        self.assertTrue(_has_repeated_pattern([1, 2, 1, 2, 1, 2]))
        self.assertFalse(_has_repeated_pattern([1, 2, 1, 2, 1]))


if __name__ == "__main__":
    unittest.main()
