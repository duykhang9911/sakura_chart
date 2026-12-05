"""Các phép kiểm tra và ghép dữ liệu khảo sát, không phụ thuộc giao diện."""

import pandas as pd


def _is_missing(value):
    """Kiểm tra một giá trị đơn lẻ có đang bị khuyết hay không."""
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _values_equal(left, right):
    """So sánh an toàn hai giá trị ô Excel."""
    try:
        result = left == right
        return False if _is_missing(result) else bool(result)
    except (TypeError, ValueError):
        return False


def _unique_label(label, used_labels):
    """Tạo tên cột duy nhất mà không ghi đè tên cột đã có."""
    candidate = str(label)
    suffix = 2
    while candidate in used_labels:
        candidate = f"{label}_{suffix}"
        suffix += 1
    used_labels.add(candidate)
    return candidate


def find_duplicate_records(dataframe, key_column):
    """Trả các nhóm ID trùng cùng vị trí dòng để người dùng đối chiếu thủ công."""
    if not isinstance(dataframe, pd.DataFrame):
        raise ValueError("Nguồn dữ liệu không phải bảng hợp lệ.")
    if dataframe.columns.has_duplicates:
        raise ValueError("Bảng có tên cột bị lặp; hãy sửa tiêu đề cột trước khi ghép.")
    if key_column not in dataframe.columns:
        raise ValueError("Không tìm thấy cột mã định danh.")
    if dataframe[key_column].isna().any():
        raise ValueError("Cột mã định danh có ô trống; hãy bổ sung mã trước khi xử lý.")

    duplicate_groups = []
    for identifier, positions in dataframe.groupby(
        key_column, sort=False
    ).indices.items():
        if len(positions) > 1:
            duplicate_groups.append(
                {
                    "id": identifier,
                    "positions": [int(position) for position in positions],
                }
            )
    return duplicate_groups


def merge_datasets(
    dataframes,
    key_columns,
    source_names=None,
    join_type="inner",
    duplicate_keep="first",
    conflict_strategy="prefer_primary",
    primary_index=0,
    duplicate_selections=None,
):
    """Khử ID trùng, ghép nhiều bảng và xử lý các trường có giá trị mâu thuẫn.

    Cột khóa của mỗi bảng có thể mang tên khác nhau. Khóa thiếu bị từ chối để
    tránh ghép nhầm các dòng trống; các cột dữ liệu trùng tên được gắn hậu tố.
    """
    dataframes = list(dataframes)
    key_columns = list(key_columns)
    if len(dataframes) < 2:
        raise ValueError("Cần chọn ít nhất hai bảng dữ liệu để ghép.")
    if len(key_columns) != len(dataframes):
        raise ValueError("Mỗi bảng cần có một cột mã định danh.")
    if join_type not in ("inner", "left", "outer"):
        raise ValueError("Cách ghép dữ liệu không hợp lệ.")
    if duplicate_keep not in ("first", "last", "manual"):
        raise ValueError("Cách giữ lại mã định danh bị trùng không hợp lệ.")
    if conflict_strategy not in ("drop_conflicts", "prefer_primary"):
        raise ValueError("Cách xử lý dữ liệu mâu thuẫn không hợp lệ.")
    if not 0 <= primary_index < len(dataframes):
        raise ValueError("Nguồn dữ liệu chính thống không hợp lệ.")
    if duplicate_keep == "manual" and duplicate_selections is not None:
        if not isinstance(duplicate_selections, dict):
            raise ValueError("Lựa chọn xử lý mã trùng không hợp lệ.")

    if source_names is None:
        source_names = [f"Nguồn {index + 1}" for index in range(len(dataframes))]
    else:
        source_names = list(source_names)
    if len(source_names) != len(dataframes):
        raise ValueError("Tên nguồn dữ liệu không khớp với số bảng.")

    cleaned = []
    rows_before = []
    duplicates_removed = []
    retained_source_positions = []
    for source_index, (dataframe, key_column) in enumerate(
        zip(dataframes, key_columns)
    ):
        if not isinstance(dataframe, pd.DataFrame):
            raise ValueError(f"Nguồn “{source_names[source_index]}” không phải bảng dữ liệu.")
        if dataframe.columns.has_duplicates:
            raise ValueError(
                f"Nguồn “{source_names[source_index]}” có tên cột bị lặp; "
                "hãy sửa tiêu đề cột trước khi ghép."
            )
        if key_column not in dataframe.columns:
            raise ValueError(
                f"Không tìm thấy cột mã định danh trong nguồn "
                f"“{source_names[source_index]}”."
            )
        if dataframe[key_column].isna().any():
            raise ValueError(
                f"Cột mã định danh của nguồn “{source_names[source_index]}” "
                "có ô trống. Hãy bổ sung mã trước khi ghép."
            )

        rows_before.append(len(dataframe))
        if duplicate_keep == "manual":
            duplicate_groups = find_duplicate_records(dataframe, key_column)
            source_selections = (duplicate_selections or {}).get(source_index, {})
            if not isinstance(source_selections, dict):
                raise ValueError("Lựa chọn xử lý mã trùng không hợp lệ.")
            duplicate_ids = {group["id"] for group in duplicate_groups}
            if set(source_selections) != duplicate_ids:
                raise ValueError(
                    f"Hãy chọn đúng một dòng để giữ lại cho từng mã trùng "
                    f"trong nguồn “{source_names[source_index]}”."
                )

            keep_rows = [True] * len(dataframe)
            for group in duplicate_groups:
                selected_position = source_selections[group["id"]]
                if selected_position not in group["positions"]:
                    raise ValueError(
                        f"Dòng được chọn để giữ mã “{group['id']}” không hợp lệ."
                    )
                for position in group["positions"]:
                    keep_rows[position] = position == selected_position
            cleaned_source = dataframe.iloc[keep_rows].copy()
            duplicates_removed.append(len(dataframe) - len(cleaned_source))
            cleaned.append(cleaned_source)
            retained_source_positions.append(
                [position for position, keep in enumerate(keep_rows) if keep]
            )
        else:
            duplicate_mask = dataframe[key_column].duplicated(keep=duplicate_keep)
            duplicates_removed.append(int(duplicate_mask.sum()))
            cleaned.append(dataframe.loc[~duplicate_mask].copy())
            retained_source_positions.append(
                (~duplicate_mask).to_numpy().nonzero()[0].tolist()
            )

    # Xác định các trường xuất hiện ở nhiều nguồn để phân biệt tên cột.
    field_sources = {}
    for source_index, (dataframe, key_column) in enumerate(zip(cleaned, key_columns)):
        for column in dataframe.columns:
            if column != key_column:
                field_sources.setdefault(column, []).append(source_index)

    used_labels = set()
    field_labels = [dict() for _ in cleaned]
    for source_index, (dataframe, key_column) in enumerate(zip(cleaned, key_columns)):
        for column in dataframe.columns:
            if column == key_column:
                continue
            if len(field_sources[column]) > 1 or column == key_columns[0]:
                label = _unique_label(f"{column}_nguon{source_index + 1}", used_labels)
            else:
                label = _unique_label(column, used_labels)
            field_labels[source_index][column] = label

    # Dùng tên khóa nội bộ để hỗ trợ các bảng có tiêu đề khóa khác nhau.
    all_original_columns = {
        column for dataframe in cleaned for column in dataframe.columns
    }
    internal_key = "__sakura_join_key__"
    while internal_key in all_original_columns or internal_key in used_labels:
        internal_key += "_"

    provenance_columns = []
    for source_index in range(len(cleaned)):
        provenance_column = f"__sakura_source_row_{source_index + 1}__"
        while provenance_column in all_original_columns or provenance_column in used_labels:
            provenance_column += "_"
        provenance_columns.append(provenance_column)

    prepared = []
    for source_index, (dataframe, key_column) in enumerate(zip(cleaned, key_columns)):
        rename_map = {key_column: internal_key}
        rename_map.update(field_labels[source_index])
        prepared_source = dataframe.rename(columns=rename_map).copy()
        prepared_source[provenance_columns[source_index]] = retained_source_positions[
            source_index
        ]
        prepared.append(prepared_source)

    merged = prepared[0]
    try:
        for next_dataframe in prepared[1:]:
            merged = pd.merge(
                merged,
                next_dataframe,
                how=join_type,
                on=internal_key,
                sort=False,
                validate="one_to_one",
                suffixes=("_nguon1", "_nguon2"),
            )
    except (pd.errors.MergeError, TypeError, ValueError) as error:
        raise ValueError(
            "Không thể ghép các cột mã định danh. Hãy kiểm tra kiểu dữ liệu "
            "và nội dung mã trong các file."
        ) from error

    # Ghi nhận từng cặp giá trị khác nhau; ô trống không được tính là mâu thuẫn.
    conflict_fields = {
        column: source_indexes
        for column, source_indexes in field_sources.items()
        if len(source_indexes) > 1
    }
    conflict_rows = [False] * len(merged)
    conflict_records = []
    positions = {column: merged.columns.get_loc(column) for column in merged.columns}
    key_values = merged[internal_key].tolist()

    for field, source_indexes in conflict_fields.items():
        for left_position in range(len(source_indexes)):
            for right_position in range(left_position + 1, len(source_indexes)):
                left_source = source_indexes[left_position]
                right_source = source_indexes[right_position]
                left_label = field_labels[left_source][field]
                right_label = field_labels[right_source][field]
                for row_index in range(len(merged)):
                    left_value = merged.iat[row_index, positions[left_label]]
                    right_value = merged.iat[row_index, positions[right_label]]
                    if (
                        _is_missing(left_value)
                        or _is_missing(right_value)
                        or _values_equal(left_value, right_value)
                    ):
                        continue

                    conflict_rows[row_index] = True
                    conflict_records.append(
                        {
                            "Mã định danh": key_values[row_index],
                            "Trường mâu thuẫn": field,
                            "Nguồn 1": source_names[left_source],
                            "Giá trị 1": left_value,
                            "Nguồn 2": source_names[right_source],
                            "Giá trị 2": right_value,
                        }
                    )

    conflict_mask = pd.Series(conflict_rows, index=merged.index, dtype=bool)
    rows_with_conflicts = int(conflict_mask.sum())
    if conflict_strategy == "drop_conflicts":
        result = merged.loc[~conflict_mask].copy()
    else:
        result = merged.copy()
        ordered_sources = [primary_index] + [
            index for index in range(len(cleaned)) if index != primary_index
        ]
        for field, source_indexes in conflict_fields.items():
            available_sources = [
                index for index in ordered_sources if index in source_indexes
            ]
            primary_label = field_labels[available_sources[0]][field]
            combined = result[primary_label].copy()
            for source_index in available_sources[1:]:
                combined = combined.combine_first(
                    result[field_labels[source_index][field]]
                )
            result[field] = combined
            result = result.drop(
                columns=[
                    field_labels[source_index][field]
                    for source_index in available_sources
                ]
            )

    source_rows_removed = []
    for source_index, dataframe in enumerate(dataframes):
        used_positions = {
            int(position)
            for position in result[provenance_columns[source_index]].dropna()
        }
        source_rows_removed.append(
            sorted(set(range(len(dataframe))) - used_positions)
        )

    result = result.drop(columns=provenance_columns)
    result = result.rename(columns={internal_key: key_columns[0]})
    conflicts = pd.DataFrame(
        conflict_records,
        columns=[
            "Mã định danh",
            "Trường mâu thuẫn",
            "Nguồn 1",
            "Giá trị 1",
            "Nguồn 2",
            "Giá trị 2",
        ],
    )
    return {
        "dataframe": result,
        "source_names": source_names,
        "join_type": join_type,
        "conflict_strategy": conflict_strategy,
        "primary_source": source_names[primary_index],
        "rows_before": rows_before,
        "duplicates_removed": duplicates_removed,
        "rows_after_deduplication": [len(dataframe) for dataframe in cleaned],
        "rows_after_merge": len(merged),
        "source_rows_removed": source_rows_removed,
        "rows_with_conflicts": rows_with_conflicts,
        "conflict_count": len(conflicts),
        "conflicts": conflicts,
    }
