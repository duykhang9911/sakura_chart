"""Tiện ích vẽ biểu đồ và tạo báo cáo nghiên cứu trong bộ nhớ."""

from io import BytesIO

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from openpyxl.drawing.image import Image as ExcelImage


_STATISTIC_LABELS = {
    "count": "Số quan sát",
    "mean": "Trung bình",
    "std": "Độ lệch chuẩn",
    "min": "Nhỏ nhất",
    "max": "Lớn nhất",
}


def _validate_dataframe(dataframe):
    """Đảm bảo đầu vào là một bảng dữ liệu hợp lệ."""
    if not isinstance(dataframe, pd.DataFrame):
        raise ValueError("Dữ liệu cần phân tích không phải là một bảng hợp lệ.")
    if dataframe.columns.has_duplicates:
        raise ValueError("Tên cột bị lặp; hãy sửa tiêu đề cột trước khi phân tích.")


def _selected_columns(dataframe, columns):
    if columns is None:
        return list(dataframe.columns)
    if isinstance(columns, (str, bytes)):
        raise ValueError("Danh sách biến cần là một tập hợp tên cột.")

    selected = list(columns)
    if len(set(selected)) != len(selected):
        raise ValueError("Danh sách biến không được chứa tên cột bị lặp.")
    if any(column not in dataframe.columns for column in selected):
        raise ValueError("Có biến được chọn không tồn tại trong dữ liệu.")
    non_numeric = [
        column
        for column in selected
        if not pd.api.types.is_numeric_dtype(dataframe[column].dtype)
        or pd.api.types.is_bool_dtype(dataframe[column].dtype)
    ]
    if non_numeric:
        raise ValueError("Thống kê và tương quan chỉ áp dụng cho biến dạng số.")
    return selected


def get_numeric_columns(dataframe, columns=None):
    """Trả các cột định lượng được chọn, không bao gồm cột đúng/sai."""
    _validate_dataframe(dataframe)
    selected_columns = _selected_columns(dataframe, columns)
    return [
        column
        for column in selected_columns
        if not pd.api.types.is_bool_dtype(dataframe[column].dtype)
        and pd.api.types.is_numeric_dtype(dataframe[column].dtype)
    ]


def descriptive_statistics(dataframe, columns=None):
    """Tính số quan sát, trung bình, độ lệch chuẩn, nhỏ nhất và lớn nhất."""
    numeric_columns = get_numeric_columns(dataframe, columns)
    if not numeric_columns:
        return pd.DataFrame(columns=["Biến"] + list(_STATISTIC_LABELS.values()))

    statistics = dataframe[numeric_columns].describe().T
    statistics = statistics.reindex(columns=list(_STATISTIC_LABELS))
    statistics = statistics.rename(columns=_STATISTIC_LABELS)
    statistics.index.name = "Biến"
    return statistics.reset_index()


def correlation_matrix(dataframe, method="pearson", columns=None):
    """Tính ma trận tương quan Pearson hoặc Spearman cho các cột định lượng."""
    _validate_dataframe(dataframe)
    if method not in ("pearson", "spearman"):
        raise ValueError("Phương pháp tương quan phải là Pearson hoặc Spearman.")

    numeric_columns = get_numeric_columns(dataframe, columns)
    if len(numeric_columns) < 2:
        raise ValueError("Cần ít nhất hai biến định lượng để tính tương quan.")

    matrix = dataframe[numeric_columns].corr(method=method)
    matrix = matrix.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if matrix.shape[0] < 2 or matrix.shape[1] < 2:
        raise ValueError("Không đủ dữ liệu hợp lệ để tính ma trận tương quan.")
    return matrix


def cronbach_alpha(
    dataframe,
    item_columns,
    reverse_items=(),
    scale_min=None,
    scale_max=None,
):
    """Tính Cronbach's Alpha trên các câu hỏi số có dữ liệu đầy đủ."""
    _validate_dataframe(dataframe)
    item_columns = list(item_columns)
    if len(item_columns) < 2 or len(set(item_columns)) != len(item_columns):
        raise ValueError("Cronbach’s Alpha cần ít nhất hai câu hỏi khác nhau.")
    if any(column not in dataframe.columns for column in item_columns):
        raise ValueError("Có câu hỏi được chọn không tồn tại trong dữ liệu.")
    if any(
        not pd.api.types.is_numeric_dtype(dataframe[column].dtype)
        or pd.api.types.is_bool_dtype(dataframe[column].dtype)
        for column in item_columns
    ):
        raise ValueError("Cronbach’s Alpha chỉ áp dụng cho các câu hỏi dạng số.")

    reverse_items = list(reverse_items)
    if len(set(reverse_items)) != len(reverse_items):
        raise ValueError("Câu hỏi đảo điểm không được chọn lặp lại.")
    if any(column not in item_columns for column in reverse_items):
        raise ValueError("Câu hỏi đảo điểm phải nằm trong danh sách câu hỏi Alpha.")
    if reverse_items and (scale_min is None or scale_max is None):
        raise ValueError("Cần khai báo cận thang điểm để đảo câu hỏi nghịch.")
    if (scale_min is None) != (scale_max is None):
        raise ValueError("Cần khai báo đồng thời cận dưới và cận trên.")

    if scale_min is not None and scale_max is not None:
        try:
            scale_min = float(scale_min)
            scale_max = float(scale_max)
        except (TypeError, ValueError) as error:
            raise ValueError("Cận thang điểm phải là số hữu hạn.") from error
        if (
            not np.isfinite(scale_min)
            or not np.isfinite(scale_max)
            or scale_min >= scale_max
        ):
            raise ValueError("Cận thang điểm phải hữu hạn và cận dưới nhỏ hơn cận trên.")

    complete_answers = dataframe[item_columns].dropna()
    if len(complete_answers) < 2:
        raise ValueError(
            "Cần ít nhất hai phiếu có câu trả lời đầy đủ cho các câu đã chọn."
        )
    complete_answers = complete_answers.copy()
    for column in reverse_items:
        if not dataframe[column].dropna().between(scale_min, scale_max).all():
            raise ValueError(
                f"Câu “{column}” có điểm ngoài cận thang đã khai báo."
            )
        complete_answers[column] = (
            scale_min + scale_max - complete_answers[column]
        )

    item_variances = complete_answers.var(axis=0, ddof=1)
    total_variance = complete_answers.sum(axis=1).var(ddof=1)
    if not np.isfinite(total_variance) or total_variance <= 0:
        raise ValueError("Không thể tính độ tin cậy vì tổng điểm không thay đổi.")

    item_count = len(item_columns)
    alpha = (item_count / (item_count - 1)) * (
        1 - item_variances.sum() / total_variance
    )
    if not np.isfinite(alpha):
        raise ValueError("Không thể tính Cronbach’s Alpha từ dữ liệu đã chọn.")
    return {
        "alpha": float(alpha),
        "item_count": item_count,
        "sample_count": len(complete_answers),
        "reverse_items": reverse_items,
        "scale_min": scale_min if reverse_items else None,
        "scale_max": scale_max if reverse_items else None,
    }


def create_distribution_figure(dataframe, column):
    """Vẽ histogram có KDE và boxplot cho một biến định lượng."""
    _validate_dataframe(dataframe)
    if column not in get_numeric_columns(dataframe):
        raise ValueError("Hãy chọn một biến định lượng để vẽ phân phối.")
    values = dataframe[column].dropna()
    try:
        values = values[np.isfinite(values)]
    except TypeError as error:
        raise ValueError("Biến đã chọn có giá trị không hợp lệ để vẽ.") from error
    if values.empty:
        raise ValueError("Biến đã chọn không có giá trị hữu hạn để vẽ.")

    figure, axes = plt.subplots(
        2,
        1,
        figsize=(9, 7),
        gridspec_kw={"height_ratios": [3, 1]},
        constrained_layout=True,
    )
    sns.histplot(values, kde=values.nunique() > 1, ax=axes[0], color="#3B82F6")
    axes[0].set_title(f"Phân phối của {column}")
    axes[0].set_xlabel(str(column))
    axes[0].set_ylabel("Tần suất")
    sns.boxplot(x=values, ax=axes[1], color="#F9A8D4")
    axes[1].set_xlabel(str(column))
    return figure


def create_correlation_figure(dataframe, method="pearson", columns=None):
    """Vẽ heatmap có ghi chú cho ma trận tương quan."""
    matrix = correlation_matrix(dataframe, method, columns=columns)
    size = min(max(6, len(matrix.columns) * 0.8), 18)
    figure, axis = plt.subplots(figsize=(size, size * 0.8), constrained_layout=True)
    sns.heatmap(
        matrix,
        annot=len(matrix.columns) <= 18,
        fmt=".2f",
        cmap="vlag",
        vmin=-1,
        vmax=1,
        center=0,
        square=True,
        linewidths=0.5,
        cbar_kws={"label": "Hệ số tương quan"},
        ax=axis,
    )
    axis.set_title(f"Ma trận tương quan {method.capitalize()}")
    return figure


def create_demographic_figure(dataframe, column, chart_type="bar"):
    """Vẽ biểu đồ cột hoặc tròn cho một biến phân loại."""
    _validate_dataframe(dataframe)
    if column not in dataframe.columns:
        raise ValueError("Không tìm thấy biến phân loại đã chọn.")
    if chart_type not in ("bar", "pie"):
        raise ValueError("Loại biểu đồ phải là cột hoặc tròn.")

    values = dataframe[column].astype("object")
    existing_labels = {str(value) for value in values.dropna().unique()}
    missing_label = "(Ô trống)"
    while missing_label in existing_labels:
        missing_label += "*"
    values = values.where(dataframe[column].notna(), missing_label)
    counts = values.value_counts(sort=True, dropna=False)
    if counts.empty:
        raise ValueError("Biến đã chọn không có giá trị để vẽ.")

    figure, axis = plt.subplots(figsize=(9, 5), constrained_layout=True)
    labels = [str(value) for value in counts.index]
    if chart_type == "pie":
        axis.pie(
            counts.to_numpy(),
            labels=labels,
            autopct="%1.1f%%",
            startangle=90,
            counterclock=False,
        )
        axis.set_title(f"Phân bố {column}")
    else:
        sns.barplot(
            x=labels,
            y=counts.to_numpy(),
            ax=axis,
            color="#3B82F6",
        )
        axis.set_title(f"Số lượng theo {column}")
        axis.set_xlabel(str(column))
        axis.set_ylabel("Số phiếu")
        axis.tick_params(axis="x", rotation=30)
    return figure


def figure_to_bytes(figure, image_format="png"):
    """Xuất biểu đồ thành ảnh độ phân giải cao trong bộ nhớ."""
    if image_format not in ("png", "svg"):
        raise ValueError("Chỉ hỗ trợ ảnh PNG hoặc SVG.")
    output = BytesIO()
    figure.savefig(
        output,
        format=image_format,
        dpi=300 if image_format == "png" else None,
        bbox_inches="tight",
    )
    return output.getvalue()


def _report_comments(dataframe, descriptive, pearson, alpha_result):
    comments = [
        f"Dữ liệu báo cáo có {len(dataframe):,} dòng và "
        f"{len(dataframe.columns):,} cột."
    ]
    missing_count = int(dataframe.isna().sum().sum())
    comments.append(f"Còn {missing_count:,} ô trống trong bảng đang phân tích.")

    if descriptive.empty:
        comments.append("Không tìm thấy biến định lượng để tổng hợp thống kê.")
    else:
        comments.append(
            f"Có {len(descriptive):,} biến định lượng; thống kê gồm số quan sát, "
            "trung bình, độ lệch chuẩn, giá trị nhỏ nhất và lớn nhất."
        )

    if pearson is not None:
        pairs = pearson.where(np.triu(np.ones(pearson.shape), k=1).astype(bool))
        if pairs.notna().any().any():
            left, right = pairs.stack().abs().idxmax()
            comments.append(
                f"Cặp biến có tương quan Pearson mạnh nhất về độ lớn là "
                f"“{left}” và “{right}” (r = {pearson.loc[left, right]:.2f}). "
                "Tương quan không tự chứng minh quan hệ nhân quả."
            )

    if alpha_result is not None:
        alpha = alpha_result["alpha"]
        if alpha < 0:
            interpretation = "âm"
        elif alpha >= 0.9:
            interpretation = "rất cao"
        elif alpha >= 0.8:
            interpretation = "tốt"
        elif alpha >= 0.7:
            interpretation = "có thể chấp nhận"
        elif alpha >= 0.6:
            interpretation = "cần cân nhắc"
        else:
            interpretation = "thấp"
        comments.append(
            f"Cronbach’s Alpha của {alpha_result['item_count']} câu hỏi là "
            f"{alpha:.3f} ({interpretation}), tính trên "
            f"{alpha_result['sample_count']} phiếu đầy đủ. Đây là nhận xét "
            "tham khảo; cần xem xét mục tiêu và bối cảnh nghiên cứu."
        )
        if alpha < 0:
            comments.append(
                "Alpha âm có thể cho thấy câu hỏi nghịch chưa được đảo điểm "
                "hoặc các mục đo không cùng chiều; cần kiểm tra dữ liệu và "
                "cấu trúc thang đo."
            )
    return comments


def _summary_table(dataframe, metadata):
    rows = [
        ("Nguồn dữ liệu", metadata.get("source_name", "Dữ liệu đã chọn")),
        ("Trang tính", metadata.get("sheet_name", "—")),
        ("Số dòng đang phân tích", len(dataframe)),
        ("Số cột", len(dataframe.columns)),
        ("Ô trống còn lại", int(dataframe.isna().sum().sum())),
        ("Dòng trùng toàn bộ", int(dataframe.duplicated().sum())),
    ]
    for label, value in metadata.get("cleaning_summary", {}).items():
        rows.append((label, value))
    for label, value in metadata.get("merge_summary", {}).items():
        rows.append((label, value))
    for line in _methodology_lines(metadata):
        rows.append(("Phương pháp xử lý", line))
    return pd.DataFrame(rows, columns=["Thông tin", "Giá trị"])


def _methodology_lines(metadata):
    methodology = metadata.get("methodology", [])
    if isinstance(methodology, str):
        return [methodology] if methodology else []
    return [str(line) for line in methodology]


def _alpha_summary(alpha_result):
    reverse_items = alpha_result.get("reverse_items", [])
    scale_min = alpha_result.get("scale_min")
    scale_max = alpha_result.get("scale_max")
    return pd.DataFrame(
        [
            {
                "Cronbach’s Alpha": alpha_result["alpha"],
                "Số câu hỏi": alpha_result["item_count"],
                "Số phiếu đầy đủ": alpha_result["sample_count"],
                "Câu nghịch đã đảo": ", ".join(map(str, reverse_items)) or "Không",
                "Thang điểm đảo": (
                    f"{_format_table_value(scale_min)}–"
                    f"{_format_table_value(scale_max)}"
                    if reverse_items
                    else "—"
                ),
            }
        ]
    )


def _format_table_value(value):
    if isinstance(value, (float, np.floating)):
        return f"{value:.3f}"
    if isinstance(value, (int, np.integer)):
        return f"{value:,}"
    return str(value)


def build_research_reports(
    title,
    dataframe,
    metadata=None,
    alpha_result=None,
    figures=None,
    columns=None,
):
    """Tạo báo cáo Word và Excel nhiều trang tính, kèm các biểu đồ đã chọn."""
    _validate_dataframe(dataframe)
    if not isinstance(title, str) or not title.strip():
        raise ValueError("Hãy nhập tiêu đề nghiên cứu.")
    metadata = metadata or {}
    figures = figures or {}

    descriptive = descriptive_statistics(dataframe, columns=columns)
    correlation_results = {}
    for method in ("pearson", "spearman"):
        try:
            correlation_results[method] = correlation_matrix(
                dataframe,
                method,
                columns=columns,
            )
        except ValueError:
            correlation_results[method] = None

    comments = _report_comments(
        dataframe,
        descriptive,
        correlation_results["pearson"],
        alpha_result,
    )
    summary = _summary_table(dataframe, metadata)
    methodology = _methodology_lines(metadata)

    document = Document()
    normal_style = document.styles["Normal"]
    normal_style.font.name = "Aptos"
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(40, 50, 65)
    document.add_heading(title.strip(), level=0)
    document.add_paragraph("Báo cáo tự động từ dữ liệu khảo sát đã chọn.")
    document.add_heading("Tóm tắt dữ liệu", level=1)
    _add_word_table(document, summary)
    document.add_heading("Phương pháp xử lý dữ liệu", level=1)
    if methodology:
        for line in methodology:
            document.add_paragraph(line, style="List Bullet")
    else:
        document.add_paragraph(
            "Không có thông tin thao tác làm sạch hoặc ghép dữ liệu cho nguồn này."
        )
    document.add_paragraph(
        "Nội dung phương pháp được tạo tự động, cần người nghiên cứu kiểm tra "
        "và chỉnh sửa.",
        style="Caption",
    )
    document.add_heading("Nhận xét tự động", level=1)
    for comment in comments:
        document.add_paragraph(comment, style="List Bullet")

    document.add_heading("Thống kê mô tả", level=1)
    if descriptive.empty:
        document.add_paragraph("Không có biến định lượng để lập bảng thống kê.")
    else:
        _add_word_table(document, descriptive)

    for method, matrix in correlation_results.items():
        document.add_heading(
            f"Ma trận tương quan {method.capitalize()}", level=1
        )
        if matrix is None:
            document.add_paragraph(
                "Không đủ biến định lượng hợp lệ để tính ma trận tương quan."
            )
        else:
            _add_word_table(document, matrix.reset_index())

    document.add_heading("Độ tin cậy thang đo", level=1)
    if alpha_result is None:
        document.add_paragraph(
            "Chưa chọn hoặc không tính Cronbach’s Alpha cho thang đo."
        )
    else:
        alpha_table = _alpha_summary(alpha_result)
        _add_word_table(document, alpha_table)

    if figures:
        document.add_heading("Biểu đồ minh họa", level=1)
        for label, figure in figures.items():
            document.add_heading(label, level=2)
            image_data = BytesIO(figure_to_bytes(figure, "png"))
            document.add_picture(image_data, width=Inches(6.2))

    word_output = BytesIO()
    document.save(word_output)

    excel_output = BytesIO()
    with pd.ExcelWriter(excel_output, engine="openpyxl") as writer:
        summary.to_excel(writer, index=False, sheet_name="Tom_tat")
        pd.DataFrame(
            {"Phương pháp xử lý": methodology}
            if methodology
            else {"Phương pháp xử lý": ["Không có thông tin thao tác làm sạch hoặc ghép dữ liệu."]}
        ).to_excel(writer, index=False, sheet_name="Phuong_phap")
        descriptive.to_excel(writer, index=False, sheet_name="Thong_ke_mo_ta")
        for method, matrix in correlation_results.items():
            if matrix is not None:
                matrix.to_excel(
                    writer,
                    sheet_name=f"Tuong_quan_{method.capitalize()}",
                )
        if alpha_result is not None:
            _alpha_summary(alpha_result).to_excel(
                writer,
                index=False,
                sheet_name="Cronbach_Alpha",
            )
        pd.DataFrame({"Nhận xét": comments}).to_excel(
            writer, index=False, sheet_name="Nhan_xet"
        )
        if figures:
            chart_sheet = writer.book.create_sheet("Bieu_do")
            for index, (label, figure) in enumerate(figures.items()):
                chart_sheet.cell(row=1 + index * 24, column=1, value=label)
                image_data = BytesIO(figure_to_bytes(figure, "png"))
                image = ExcelImage(image_data)
                image.width = 640
                image.height = 420
                chart_sheet.add_image(image, f"A{2 + index * 24}")

    return word_output.getvalue(), excel_output.getvalue()


def _add_word_table(document, dataframe):
    """Thêm bảng Word có hàng tiêu đề và định dạng số dễ đọc."""
    table = document.add_table(rows=1, cols=len(dataframe.columns))
    table.style = "Light Shading Accent 1"
    for cell, label in zip(table.rows[0].cells, dataframe.columns):
        cell.text = str(label)
    for row in dataframe.itertuples(index=False, name=None):
        cells = table.add_row().cells
        for cell, value in zip(cells, row):
            cell.text = _format_table_value(value)
