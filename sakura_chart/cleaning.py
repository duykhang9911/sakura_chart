"""Pure data-cleaning helpers used by the Streamlit interface."""

import numpy as np
import pandas as pd


_FILL_METHODS = ("mean", "median", "mode", "drop")


def _selected_columns(dataframe, columns):
    if columns is None:
        return list(dataframe.columns)
    if isinstance(columns, (str, bytes)):
        raise ValueError("Danh sách cột cần là một tập hợp tên cột.")

    selected = list(columns)
    if len(set(selected)) != len(selected):
        raise ValueError("Danh sách cột không được chứa tên bị lặp.")
    if any(column not in dataframe.columns for column in selected):
        raise ValueError("Có cột được chọn không tồn tại trong dữ liệu.")
    return selected


def fill_missing(dataframe, method, columns=None):
    """Điền hoặc xóa ô trống trên các cột được chọn, không sửa bảng nguồn."""
    if method not in _FILL_METHODS:
        raise ValueError("Cách xử lý ô trống không hợp lệ.")

    selected_columns = _selected_columns(dataframe, columns)
    result = dataframe.copy()
    if method == "drop":
        if not selected_columns:
            return result, []
        empty_columns = [
            column
            for column in selected_columns
            if len(result) > 0 and result[column].isna().all()
        ]
        return result.dropna(subset=selected_columns).copy(), empty_columns

    skipped_columns = []
    for column in selected_columns:
        if not result[column].isna().any():
            continue
        if result[column].isna().all():
            skipped_columns.append(column)
            continue

        if method in ("mean", "median"):
            is_numeric = (
                pd.api.types.is_numeric_dtype(result[column].dtype)
                and not pd.api.types.is_bool_dtype(result[column].dtype)
            )
            if not is_numeric:
                skipped_columns.append(column)
                continue
            fill_value = (
                result[column].mean()
                if method == "mean"
                else result[column].median()
            )
        else:
            modes = result[column].mode(dropna=True)
            if modes.empty:
                skipped_columns.append(column)
                continue
            fill_value = modes.iloc[0]

        if (
            method in ("mean", "median")
            and pd.api.types.is_extension_array_dtype(result[column].dtype)
            and pd.api.types.is_integer_dtype(result[column].dtype)
            and not float(fill_value).is_integer()
        ):
            result[column] = result[column].astype("float64").fillna(fill_value)
        else:
            result[column] = result[column].fillna(fill_value)

    return result, skipped_columns


def fractional_imputation_columns(dataframe, method, columns=None):
    """Trả các cột số nguyên có thể nhận giá trị Mean/Median thập phân."""
    if method not in ("mean", "median"):
        return []

    selected_columns = _selected_columns(dataframe, columns)
    fractional_columns = []
    for column in selected_columns:
        values = dataframe[column]
        if (
            not values.isna().any()
            or not pd.api.types.is_numeric_dtype(values.dtype)
            or pd.api.types.is_bool_dtype(values.dtype)
        ):
            continue

        observed_values = values.dropna().to_numpy(dtype=float)
        if observed_values.size == 0 or not np.isfinite(observed_values).all():
            continue
        if not np.isclose(observed_values % 1, 0).all():
            continue

        fill_value = values.mean() if method == "mean" else values.median()
        if not float(fill_value).is_integer():
            fractional_columns.append(column)
    return fractional_columns


def _iqr_details(dataframe, k, columns):
    try:
        k = float(k)
    except (TypeError, ValueError) as error:
        raise ValueError("Hệ số IQR phải là số hữu hạn không âm.") from error
    if not np.isfinite(k) or k < 0:
        raise ValueError("Hệ số IQR phải là số hữu hạn không âm.")

    if columns is None:
        selected_columns = [
            column
            for column in dataframe.select_dtypes(include=[np.number]).columns
            if not pd.api.types.is_bool_dtype(dataframe[column].dtype)
        ]
    else:
        selected_columns = _selected_columns(dataframe, columns)
    non_numeric = [
        column
        for column in selected_columns
        if not pd.api.types.is_numeric_dtype(dataframe[column].dtype)
        or pd.api.types.is_bool_dtype(dataframe[column].dtype)
    ]
    if non_numeric:
        raise ValueError("IQR chỉ áp dụng cho các cột số đã chọn.")

    keep_rows = np.ones(len(dataframe), dtype=bool)
    details = []
    for column in selected_columns:
        values = dataframe[column].dropna()
        if values.empty:
            details.append(
                {
                    "column": column,
                    "q1": None,
                    "q3": None,
                    "iqr": None,
                    "outliers": 0,
                    "zero_iqr": False,
                }
            )
            continue

        q1 = values.quantile(0.25)
        q3 = values.quantile(0.75)
        iqr = q3 - q1
        lower_bound = q1 - k * iqr
        upper_bound = q3 + k * iqr
        in_range = dataframe[column].between(lower_bound, upper_bound).fillna(True)
        outside = ~in_range.to_numpy(dtype=bool)
        keep_rows &= ~outside
        details.append(
            {
                "column": column,
                "q1": float(q1),
                "q3": float(q3),
                "iqr": float(iqr),
                "outliers": int(outside.sum()),
                "zero_iqr": bool(iqr == 0),
            }
        )
    return keep_rows, details


def summarize_iqr_outliers(dataframe, k=1.5, columns=None):
    """Tính trước số dòng IQR dự kiến loại và các cột có IQR bằng 0."""
    keep_rows, details = _iqr_details(dataframe, k, columns)
    return {
        "rows_to_remove": int((~keep_rows).sum()),
        "by_column": details,
        "zero_iqr_columns": [
            detail["column"] for detail in details if detail["zero_iqr"]
        ],
    }


def remove_outliers_iqr(dataframe, k=1.5, columns=None):
    """Loại dòng ngoại lai IQR nếu bất kỳ cột số được chọn nào nằm ngoài ngưỡng."""
    keep_rows, _ = _iqr_details(dataframe, k, columns)
    return dataframe.loc[keep_rows].copy(), int((~keep_rows).sum())


def _has_repeated_pattern(values, min_repetitions=3):
    """Kiểm tra toàn bộ chuỗi có lặp chu kỳ dài từ hai giá trị hay không."""
    sequence_length = len(values)
    for pattern_length in range(2, sequence_length // min_repetitions + 1):
        if sequence_length % pattern_length != 0:
            continue
        if all(
            values[index] == values[index % pattern_length]
            for index in range(sequence_length)
        ):
            return True
    return False


def remove_response_bias(
    dataframe,
    question_columns,
    reverse_pairs=(),
    detect_straightlining=True,
    detect_patterns=True,
    detect_reverse_conflicts=True,
    min_pattern_repetitions=3,
):
    """Loại phiếu khớp quy tắc sàng lọc đã chọn trên bản sao dữ liệu."""
    question_columns = list(question_columns)
    if min_pattern_repetitions < 2:
        raise ValueError("Số lần lặp tối thiểu phải từ 2 trở lên.")
    if any(column not in dataframe.columns for column in question_columns):
        raise ValueError("Có cột câu hỏi không tồn tại trong trang tính.")

    pairs = []
    for pair in reverse_pairs:
        if len(pair) != 2 or pair[0] == pair[1]:
            raise ValueError("Mỗi cặp câu thuận/nghịch phải gồm hai cột khác nhau.")
        if any(column not in dataframe.columns for column in pair):
            raise ValueError("Có cột trong cặp câu thuận/nghịch không tồn tại.")
        pairs.append(tuple(pair))

    row_count = len(dataframe)
    matches = {
        "straightlining": np.zeros(row_count, dtype=bool),
        "repeated_pattern": np.zeros(row_count, dtype=bool),
        "reverse_conflict": np.zeros(row_count, dtype=bool),
    }

    if question_columns:
        question_data = dataframe.loc[:, question_columns]
        if detect_straightlining:
            answered_count = question_data.notna().sum(axis=1).to_numpy()
            unique_count = question_data.nunique(axis=1, dropna=True).to_numpy()
            matches["straightlining"] = (answered_count >= 2) & (unique_count == 1)

        if detect_patterns:
            for row_index, values in enumerate(
                question_data.itertuples(index=False, name=None)
            ):
                if all(pd.notna(value) for value in values):
                    matches["repeated_pattern"][row_index] = _has_repeated_pattern(
                        values, min_pattern_repetitions
                    )

    if detect_reverse_conflicts:
        for positive_column, reverse_column in pairs:
            positive_answers = pd.to_numeric(
                dataframe[positive_column], errors="coerce"
            )
            reverse_answers = pd.to_numeric(
                dataframe[reverse_column], errors="coerce"
            )
            same_high_answer = (
                positive_answers.isin((4, 5))
                & positive_answers.eq(reverse_answers)
            )
            matches["reverse_conflict"] |= same_high_answer.fillna(False).to_numpy(
                dtype=bool
            )

    counts = {
        rule: int(rule_matches.sum())
        for rule, rule_matches in matches.items()
    }
    remove_rows = np.zeros(row_count, dtype=bool)
    for rule_matches in matches.values():
        remove_rows |= rule_matches
    return dataframe.iloc[~remove_rows].copy(), counts
