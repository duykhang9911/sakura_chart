import unittest

import pandas as pd

from sakura_chart.data_merge import merge_datasets


class MergeDatasetsTests(unittest.TestCase):
    def setUp(self):
        self.demographics = pd.DataFrame(
            {
                "ID": [1, 1, 2, 3],
                "Gender": ["F", "X", "M", "F"],
                "Age": [20, 99, 30, 40],
            }
        )
        self.survey = pd.DataFrame(
            {
                "Respondent": [1, 2, 4],
                "Gender": ["F", "F", "M"],
                "Score": [5, 4, 3],
            }
        )

    def test_removes_duplicate_ids_and_applies_join_type(self):
        inner = merge_datasets(
            [self.demographics, self.survey],
            ["ID", "Respondent"],
            join_type="inner",
        )
        left = merge_datasets(
            [self.demographics, self.survey],
            ["ID", "Respondent"],
            join_type="left",
        )
        outer = merge_datasets(
            [self.demographics, self.survey],
            ["ID", "Respondent"],
            join_type="outer",
        )

        self.assertEqual(inner["duplicates_removed"], [1, 0])
        self.assertEqual(len(inner["dataframe"]), 2)
        self.assertEqual(len(left["dataframe"]), 3)
        self.assertEqual(len(outer["dataframe"]), 4)
        self.assertEqual(inner["source_rows_removed"], [[1, 3], [2]])

    def test_drops_rows_with_conflicts_and_keeps_source_columns(self):
        result = merge_datasets(
            [self.demographics, self.survey],
            ["ID", "Respondent"],
            join_type="outer",
            conflict_strategy="drop_conflicts",
        )

        self.assertEqual(result["rows_with_conflicts"], 1)
        self.assertEqual(result["conflict_count"], 1)
        self.assertEqual(len(result["dataframe"]), 3)
        self.assertEqual(result["source_rows_removed"], [[1, 2], [1]])
        self.assertIn("Gender_nguon1", result["dataframe"].columns)
        self.assertIn("Gender_nguon2", result["dataframe"].columns)

    def test_prefers_selected_source_and_fills_its_empty_values(self):
        first = pd.DataFrame({"id": [1], "comment": [None], "status": ["old"]})
        second = pd.DataFrame(
            {"respondent_id": [1], "comment": ["available"], "status": ["new"]}
        )
        result = merge_datasets(
            [first, second],
            ["id", "respondent_id"],
            source_names=["First", "Official"],
            conflict_strategy="prefer_primary",
            primary_index=1,
        )

        self.assertEqual(result["dataframe"].loc[0, "comment"], "available")
        self.assertEqual(result["dataframe"].loc[0, "status"], "new")
        self.assertEqual(result["primary_source"], "Official")
        self.assertTrue(result["dataframe"].columns.is_unique)
        self.assertEqual(result["source_rows_removed"], [[], []])
        self.assertFalse(
            any("sakura_source_row" in str(column) for column in result["dataframe"])
        )

    def test_manual_duplicate_review_keeps_the_selected_row(self):
        source = pd.DataFrame(
            {"id": [1, 1, 2], "quality": ["incomplete", "verified", "other"]}
        )
        result = merge_datasets(
            [source, pd.DataFrame({"id": [1, 2], "score": [5, 4]})],
            ["id", "id"],
            duplicate_keep="manual",
            duplicate_selections={0: {1: 1}},
        )

        selected_row = result["dataframe"].loc[
            result["dataframe"]["id"] == 1, "quality"
        ].iloc[0]
        self.assertEqual(selected_row, "verified")
        self.assertEqual(result["duplicates_removed"], [1, 0])

        with self.assertRaises(ValueError):
            merge_datasets(
                [source, pd.DataFrame({"id": [1, 2]})],
                ["id", "id"],
                duplicate_keep="manual",
            )

    def test_rejects_missing_ids_without_mutating_sources(self):
        source = pd.DataFrame({"id": [1, None], "value": ["a", "b"]})
        original = source.copy(deep=True)

        with self.assertRaises(ValueError):
            merge_datasets(
                [source, pd.DataFrame({"id": [1], "other": ["x"]})],
                ["id", "id"],
            )

        pd.testing.assert_frame_equal(source, original)


if __name__ == "__main__":
    unittest.main()
