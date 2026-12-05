"""Tiện ích xuất workbook Excel và đánh dấu các dòng cần đối chiếu."""

import io
from numbers import Integral

import pandas as pd
from openpyxl.styles import PatternFill


_REMOVED_ROW_FILL = PatternFill(
    fill_type="solid",
    fgColor="FFFFC7CE",
)


def to_excel_bytes(sheets, highlighted_rows=None):
    """Xuất các trang tính; ``highlighted_rows`` nhận vị trí dòng bắt đầu từ 0."""
    if not sheets:
        raise ValueError("Không có trang tính để xuất.")

    highlighted_rows = highlighted_rows or {}
    unknown_sheets = set(highlighted_rows) - set(sheets)
    if unknown_sheets:
        raise ValueError("Có trang tính cần tô màu không tồn tại trong workbook.")

    normalized_rows = {}
    for sheet_name, positions in highlighted_rows.items():
        if sheet_name not in sheets:
            raise ValueError("Có trang tính cần tô màu không tồn tại trong workbook.")
        if isinstance(positions, (str, bytes)):
            raise ValueError("Vị trí dòng cần tô màu không hợp lệ.")

        valid_positions = set()
        try:
            position_values = list(positions)
        except TypeError as error:
            raise ValueError("Vị trí dòng cần tô màu không hợp lệ.") from error

        for position in position_values:
            if (
                isinstance(position, bool)
                or not isinstance(position, Integral)
                or position < 0
                or position >= len(sheets[sheet_name])
            ):
                raise ValueError("Vị trí dòng cần tô màu nằm ngoài dữ liệu.")
            valid_positions.add(int(position))
        normalized_rows[sheet_name] = valid_positions

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, dataframe in sheets.items():
            dataframe.to_excel(writer, index=False, sheet_name=sheet_name)

        for sheet_name, positions in normalized_rows.items():
            worksheet = writer.book[sheet_name]
            for position in positions:
                excel_row = position + 2
                for cell in worksheet[excel_row]:
                    cell.fill = _REMOVED_ROW_FILL

    output.seek(0)
    return output.getvalue()
