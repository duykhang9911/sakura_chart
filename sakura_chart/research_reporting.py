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


def get_numeric_columns(dataframe):
    """Trả các cột định lượng, không bao gồm cột đúng/sai."""
    _validate_dataframe(dataframe)
    return [
        column
        for column in dataframe.select_dtypes(include=[np.number]).columns
        if not pd.api.types.is_bool_dtype(dataframe[column].dtype)
    ]


def descriptive_statistics(dataframe):
    """Tính số quan sát, trung bình, độ lệch chuẩn, nhỏ nhất và lớn nhất."""
    columns = get_numeric_columns(dataframe)
    if not columns:
        return pd.DataFrame(columns=["Biến"] + list(_STATISTIC_LABELS.values()))

    statistics = dataframe[columns].describe().T
    statistics = statistics.reindex(columns=list(_STATISTIC_LABELS))
    statistics = statistics.rename(columns=_STATISTIC_LABELS)
    statistics.index.name = "Biến"
    return statistics.reset_index()


def correlation_matrix(dataframe, method="pearson"):
    """Tính ma trận tương quan Pearson hoặc Spearman cho các cột định lượng."""
    _validate_dataframe(dataframe)
    if method not in ("pearson", "spearman"):
        raise ValueError("Phương pháp tương quan phải là Pearson hoặc Spearman.")

    columns = get_numeric_columns(dataframe)
    if len(columns) < 2:
        raise ValueError("Cần ít nhất hai biến định lượng để tính tương quan.")

    matrix = dataframe[columns].corr(method=method)
    matrix = matrix.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if matrix.shape[0] < 2 or matrix.shape[1] < 2:
        raise ValueError("Không đủ dữ liệu hợp lệ để tính ma trận tương quan.")
    return matrix


def cronbach_alpha(dataframe, item_columns):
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

    complete_answers = dataframe[item_columns].dropna()
    if len(complete_answers) < 2:
        raise ValueError(
            "Cần ít nhất hai phiếu có câu trả lời đầy đủ cho các câu đã chọn."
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


def create_correlation_figure(dataframe, method="pearson"):
    """Vẽ heatmap có ghi chú cho ma trận tương quan."""
    matrix = correlation_matrix(dataframe, method)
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
        if alpha >= 0.9:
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
    return pd.DataFrame(rows, columns=["Thông tin", "Giá trị"])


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
):
    """Tạo báo cáo Word và Excel nhiều trang tính, kèm các biểu đồ đã chọn."""
    _validate_dataframe(dataframe)
    if not isinstance(title, str) or not title.strip():
        raise ValueError("Hãy nhập tiêu đề nghiên cứu.")
    metadata = metadata or {}
    figures = figures or {}

    descriptive = descriptive_statistics(dataframe)
    correlation_results = {}
    for method in ("pearson", "spearman"):
        try:
            correlation_results[method] = correlation_matrix(dataframe, method)
        except ValueError:
            correlation_results[method] = None

    comments = _report_comments(
        dataframe,
        descriptive,
        correlation_results["pearson"],
        alpha_result,
    )
    summary = _summary_table(dataframe, metadata)

    document = Document()
    normal_style = document.styles["Normal"]
    normal_style.font.name = "Aptos"
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(40, 50, 65)
    document.add_heading(title.strip(), level=0)
    document.add_paragraph("Báo cáo tự động từ dữ liệu khảo sát đã chọn.")
    document.add_heading("Tóm tắt dữ liệu", level=1)
    _add_word_table(document, summary)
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
        alpha_table = pd.DataFrame(
            [
                {
                    "Cronbach’s Alpha": alpha_result["alpha"],
                    "Số câu hỏi": alpha_result["item_count"],
                    "Số phiếu đầy đủ": alpha_result["sample_count"],
                }
            ]
        )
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
        descriptive.to_excel(writer, index=False, sheet_name="Thong_ke_mo_ta")
        for method, matrix in correlation_results.items():
            if matrix is not None:
                matrix.to_excel(
                    writer,
                    sheet_name=f"Tuong_quan_{method.capitalize()}",
                )
        if alpha_result is not None:
            pd.DataFrame(
                [
                    {
                        "Cronbach’s Alpha": alpha_result["alpha"],
                        "Số câu hỏi": alpha_result["item_count"],
                        "Số phiếu đầy đủ": alpha_result["sample_count"],
                    }
                ]
            ).to_excel(writer, index=False, sheet_name="Cronbach_Alpha")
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
