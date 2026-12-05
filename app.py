import io
import os
import zipfile
from xml.etree.ElementTree import ParseError

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException
from xlrd.biffh import XLRDError

from sakura_chart.cleaning import (
    fill_missing,
    fractional_imputation_columns,
    remove_outliers_iqr,
    remove_response_bias,
    summarize_iqr_outliers,
)
from sakura_chart.data_merge import find_duplicate_records, merge_datasets
from sakura_chart.excel_export import to_excel_bytes
from sakura_chart.research_reporting import (
    build_research_reports,
    correlation_matrix,
    create_correlation_figure,
    create_demographic_figure,
    create_distribution_figure,
    cronbach_alpha,
    descriptive_statistics,
    figure_to_bytes,
    get_numeric_columns,
)


def load_excel(uploaded_file):
    """Đọc tất cả trang tính theo thứ tự gốc và trả về ánh xạ tên trang, dữ liệu."""
    file_name = getattr(uploaded_file, "name", "")
    extension = os.path.splitext(file_name)[1].lower()
    engines = {".xlsx": "openpyxl", ".xls": "xlrd"}
    if extension not in engines:
        raise ValueError("Chỉ nhận file Excel có đuôi .xlsx hoặc .xls.")

    file_bytes = uploaded_file.getvalue()
    if not file_bytes:
        raise ValueError("File không có nội dung.")

    sheets = {}
    with pd.ExcelFile(io.BytesIO(file_bytes), engine=engines[extension]) as workbook:
        for sheet_name in workbook.sheet_names:
            sheets[sheet_name] = pd.read_excel(workbook, sheet_name=sheet_name)
    if not sheets:
        raise ValueError("File Excel không có trang tính để đọc.")
    return sheets


def get_missing_summary(dataframe):
    """Tạo bảng kiểu dữ liệu và số ô trống của từng cột."""
    missing_count = dataframe.isna().sum()
    row_count = len(dataframe)
    missing_percent = (
        missing_count.div(row_count).mul(100)
        if row_count
        else missing_count.astype(float)
    )

    data_types = []
    for column in dataframe.columns:
        dtype = dataframe[column].dtype
        if pd.api.types.is_bool_dtype(dtype):
            data_types.append("Đúng/Sai")
        elif pd.api.types.is_numeric_dtype(dtype):
            data_types.append("Số")
        elif pd.api.types.is_datetime64_any_dtype(dtype):
            data_types.append("Ngày tháng")
        else:
            data_types.append("Văn bản")

    return pd.DataFrame(
        {
            "Cột": dataframe.columns,
            "Kiểu dữ liệu": data_types,
            "Số ô trống": missing_count.to_numpy(),
            "Tỉ lệ %": missing_percent.round(2).to_numpy(),
        }
    )


def dataframe_to_html(dataframe):
    """Chuyển bảng xem trước thành HTML an toàn để hiển thị trong trình duyệt."""
    return dataframe.to_html(index=False, escape=True, border=0)


def reset_uploaded_data():
    """Xóa kết quả của workbook cũ khi người dùng chọn file mới."""
    st.session_state.df_raw = None
    st.session_state.file_name = None
    st.session_state.sheet_names = []
    st.session_state.df_clean = None
    st.session_state.last_result = None
    st.session_state.report_files = None
    st.session_state.upload_version += 1


def reset_merge_result():
    """Ẩn kết quả ghép cũ khi người dùng chọn lại các file nguồn."""
    st.session_state.merge_result = None
    st.session_state.merge_audit_sheets = None
    st.session_state.merge_audit_rows = None
    st.session_state.report_files = None


def reset_merge_upload():
    """Đổi khóa các lựa chọn thủ công khi bộ file ghép thay đổi."""
    reset_merge_result()
    st.session_state.merge_upload_version += 1


def reset_cleaning_result():
    """Ẩn kết quả cũ khi thay đổi trang tính hoặc cột sàng lọc."""
    st.session_state.df_clean = None
    st.session_state.last_result = None
    st.session_state.report_files = None


def reset_fill_column_choices(widget_prefix, sheet_count):
    """Đặt lại mặc định cột điền khi người dùng đổi phương pháp."""
    reset_cleaning_result()
    for sheet_index in range(sheet_count):
        st.session_state.pop(f"{widget_prefix}_fill_columns_{sheet_index}", None)


def reset_report_result():
    """Ẩn báo cáo cũ khi người dùng thay đổi dữ liệu hoặc lựa chọn."""
    st.session_state.report_files = None


def get_analysis_sources():
    """Liệt kê các bản dữ liệu có thể chọn để vẽ và lập báo cáo."""
    sources = {}
    if st.session_state.df_clean is not None:
        sources["cleaned"] = (
            "Dữ liệu đã làm sạch",
            st.session_state.df_clean,
        )
    if st.session_state.merge_result is not None:
        sources["merged"] = (
            "Dữ liệu đã ghép",
            {"Dữ liệu đã ghép": st.session_state.merge_result["dataframe"]},
        )
    if st.session_state.df_raw is not None:
        sources["raw"] = ("Dữ liệu gốc", st.session_state.df_raw)
    return sources


def get_report_metadata(source_key, source_label, sheet_name):
    """Tạo phần mô tả quy trình từ thống kê làm sạch/ghép đang có trong phiên."""
    metadata = {
        "source_name": source_label,
        "sheet_name": sheet_name,
    }
    if source_key == "cleaned" and st.session_state.last_result is not None:
        sheet_result = st.session_state.last_result["by_sheet"].get(sheet_name)
        if sheet_result is not None and sheet_result["selected"]:
            metadata["cleaning_summary"] = {
                "Số dòng trước làm sạch": sheet_result["rows_before"],
                "Số dòng sau làm sạch": sheet_result["rows_after"],
                "Phiếu bị sàng lọc": sheet_result["bias_removed"],
                "Dòng thiếu đã xóa": sheet_result["missing_removed"],
                "Dòng ngoại lai đã xóa": sheet_result["outliers_removed"],
                "Ô trống đã điền": sheet_result["filled_cells"],
            }
            config = sheet_result.get("processing_config")
            if config is None:
                metadata["methodology"] = [
                    "Cấu hình làm sạch của kết quả phiên cũ chưa được lưu."
                ]
                return metadata
            rule_labels = {
                "straightlining": "đáp án đồng loạt",
                "repeated_pattern": "chuỗi lặp",
                "reverse_conflicts": "cặp thuận/nghịch cùng điểm cao",
            }
            enabled_rules = [
                label
                for rule, label in rule_labels.items()
                if config["screening_rules"][rule]
            ]
            if enabled_rules:
                reason_counts = sheet_result["bias_by_reason"]
                metadata["methodology"] = [
                    "Sàng lọc phiếu theo: " + ", ".join(enabled_rules) + ".",
                    (
                        "Lượt đánh dấu theo từng quy tắc: "
                        + ", ".join(
                            f"{rule_labels[rule]} "
                            f"{reason_counts[rule]}"
                            for rule in rule_labels
                            if config["screening_rules"][rule]
                        )
                        + ". Các lượt có thể chồng lặp; mỗi phiếu bị loại chỉ "
                        "tính một lần."
                    ),
                ]
            else:
                metadata["methodology"] = [
                    "Không bật quy tắc sàng lọc phiếu."
                ]

            fill_method_labels = {
                "mean": "Mean",
                "median": "Median",
                "mode": "Mode",
                "drop": "Xóa dòng có ô trống",
            }
            fill_columns = ", ".join(map(str, config["fill_columns"])) or "không có"
            if config["missing_method"] == "drop":
                metadata["methodology"].append(
                    f"{fill_method_labels[config['missing_method']]} trên các cột: "
                    f"{fill_columns}."
                )
            else:
                metadata["methodology"].append(
                    f"Điền ô trống bằng {fill_method_labels[config['missing_method']]} "
                    f"trên các cột: {fill_columns}."
                )
            metadata["methodology"].append(
                f"Ô trống đã điền: {sheet_result['filled_cells']}."
            )
            if config["filter_outliers"]:
                iqr_columns = ", ".join(map(str, config["iqr_columns"])) or "không có"
                metadata["methodology"].append(
                    f"Lọc IQR với k = {config['iqr_factor']:g} trên các cột: "
                    f"{iqr_columns}; số dòng bị loại: "
                    f"{sheet_result['outliers_removed']}."
                )
            else:
                metadata["methodology"].append("Không bật lọc ngoại lai IQR.")
        elif sheet_result is not None:
            metadata["methodology"] = [
                "Trang tính này không được chọn làm sạch; dữ liệu gốc được giữ nguyên."
            ]
    if source_key == "merged" and st.session_state.merge_result is not None:
        merge_result = st.session_state.merge_result
        join_labels = {
            "inner": "Inner (chỉ ID có ở mọi nguồn)",
            "left": "Left (giữ ID của nguồn chính)",
            "outer": "Outer (giữ mọi ID)",
        }
        conflict_labels = {
            "drop_conflicts": "loại dòng có mâu thuẫn",
            "prefer_primary": (
                f"ưu tiên nguồn chính “{merge_result['primary_source']}”"
            ),
        }
        metadata["merge_summary"] = {
            "Số file nguồn": len(merge_result["source_names"]),
            "Mã trùng đã loại": sum(merge_result["duplicates_removed"]),
            "Dòng có mâu thuẫn": merge_result["rows_with_conflicts"],
            "Dòng sau khi ghép": len(merge_result["dataframe"]),
        }
        metadata["methodology"] = [
            "Ghép dữ liệu theo kiểu "
            + join_labels.get(merge_result["join_type"], merge_result["join_type"])
            + ".",
            "Mã định danh trùng đã loại: "
            + str(sum(merge_result["duplicates_removed"]))
            + ".",
            "Xử lý mâu thuẫn bằng cách "
            + conflict_labels.get(
                merge_result["conflict_strategy"],
                merge_result["conflict_strategy"],
            )
            + f"; số dòng có mâu thuẫn: {merge_result['rows_with_conflicts']}.",
            f"Số dòng sau ghép: {len(merge_result['dataframe'])}.",
        ]
    return metadata


def get_default_analysis_columns(source_key, sheet_name, numeric_columns):
    """Ưu tiên câu hỏi số đã chọn; nếu chưa khai báo thì dùng mọi biến số."""
    if source_key in ("cleaned", "raw") and sheet_name in st.session_state.sheet_names:
        sheet_index = st.session_state.sheet_names.index(sheet_name)
        widget_prefix = f"workbook_{st.session_state.upload_version}"
        selected_questions = st.session_state.get(
            f"{widget_prefix}_questions_{sheet_index}",
            [],
        )
        question_columns = [
            column
            for column in numeric_columns
            if column in selected_questions
        ]
        if question_columns:
            return question_columns
    return list(numeric_columns)


def get_default_reverse_items(source_key, sheet_name, available_items):
    """Dùng các câu nghịch đã khai báo cho sàng lọc nếu vẫn được chọn."""
    if source_key not in ("cleaned", "raw"):
        return []
    if sheet_name not in st.session_state.sheet_names:
        return []

    sheet_index = st.session_state.sheet_names.index(sheet_name)
    widget_prefix = f"workbook_{st.session_state.upload_version}"
    pair_count = int(
        st.session_state.get(f"{widget_prefix}_pair_count_{sheet_index}", 0)
    )
    reverse_items = []
    for pair_index in range(pair_count):
        reverse_item = st.session_state.get(
            f"{widget_prefix}_reverse_{sheet_index}_{pair_index}"
        )
        if reverse_item in available_items and reverse_item not in reverse_items:
            reverse_items.append(reverse_item)
    return reverse_items


def render_chart_download(figure, chart_name, key_prefix):
    """Hiển thị biểu đồ và tạo hai nút tải PNG/SVG."""
    png_data = figure_to_bytes(figure, "png")
    svg_data = figure_to_bytes(figure, "svg")
    st.pyplot(figure, clear_figure=False)
    download_columns = st.columns(2)
    download_columns[0].download_button(
        f"Tải {chart_name} (PNG)",
        data=png_data,
        file_name=f"{key_prefix}.png",
        mime="image/png",
        key=f"{key_prefix}_png",
    )
    download_columns[1].download_button(
        f"Tải {chart_name} (SVG)",
        data=svg_data,
        file_name=f"{key_prefix}.svg",
        mime="image/svg+xml",
        key=f"{key_prefix}_svg",
    )
    plt.close(figure)


def reset_question_setup(widget_prefix, sheet_index, pair_count_limit):
    """Xóa các cặp đã cấu hình khi người dùng đổi danh sách câu hỏi."""
    reset_cleaning_result()
    pair_count_key = f"{widget_prefix}_pair_count_{sheet_index}"
    st.session_state[pair_count_key] = 0
    for pair_index in range(pair_count_limit):
        st.session_state.pop(
            f"{widget_prefix}_positive_{sheet_index}_{pair_index}", None
        )
        st.session_state.pop(
            f"{widget_prefix}_reverse_{sheet_index}_{pair_index}", None
        )


st.set_page_config(
    page_title="Sakura Chart | Dữ liệu khảo sát",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    :root {
        --sc-blue: #3B82F6;
        --sc-blue-deep: #2563EB;
        --sc-blue-light: #DBEAFE;
        --sc-blue-soft: #EFF6FF;
        --sc-pink: #F9A8D4;
        --sc-pink-hover: #F472B6;
        --sc-pink-text: #831843;
        --sc-text: #1E293B;
        --sc-muted: #64748B;
        --sc-border: #E2E8F0;
        --sc-page: #F8FAFC;
    }

    html, body, [class*="css"] {
        font-family: Inter, "Be Vietnam Pro", Roboto, system-ui, sans-serif;
    }

    [data-testid="stAppViewContainer"] {
        background: var(--sc-page);
        color: var(--sc-text);
    }

    [data-testid="stHeader"] {
        background: rgba(255, 255, 255, 0.96);
        border-bottom: 1px solid var(--sc-border);
    }

    .main .block-container {
        max-width: 1280px;
        padding: 2rem 2rem 3.5rem;
    }

    .app-hero {
        position: relative;
        overflow: hidden;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 2rem;
        margin-bottom: 1.75rem;
        padding: clamp(1.5rem, 4vw, 2.75rem);
        border: 1px solid var(--sc-border);
        border-radius: 20px;
        background: #FFFFFF;
        box-shadow: 0 8px 24px rgba(37, 99, 235, 0.06);
    }

    .app-hero::after {
        position: absolute;
        top: -4rem;
        right: 3rem;
        width: 13rem;
        height: 13rem;
        border: 1.5rem solid var(--sc-blue-soft);
        border-radius: 50%;
        content: "";
        pointer-events: none;
    }

    .app-hero__copy {
        position: relative;
        z-index: 1;
        max-width: 760px;
    }

    .app-hero__eyebrow {
        margin: 0 0 0.6rem;
        color: var(--sc-blue-deep);
        font-size: 0.78rem;
        font-weight: 700;
        letter-spacing: 0.12em;
        text-transform: uppercase;
    }

    .app-hero h1 {
        margin: 0;
        color: var(--sc-text);
        font-size: clamp(1.8rem, 4vw, 2.65rem);
        font-weight: 700;
        letter-spacing: -0.04em;
        line-height: 1.2;
    }

    .app-hero h1 span {
        color: var(--sc-blue-deep);
    }

    .app-hero__description {
        max-width: 650px;
        margin: 0.85rem 0 0;
        color: var(--sc-muted);
        font-size: 1rem;
        line-height: 1.65;
    }

    h2, h3 {
        color: var(--sc-text);
        font-weight: 700;
        letter-spacing: -0.02em;
    }

    div[data-testid="stTabs"] button[data-baseweb="tab"] {
        min-height: 3rem;
        color: var(--sc-muted);
        font-weight: 600;
    }

    div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] {
        color: var(--sc-blue-deep);
    }

    div[data-testid="stTabs"] div[data-baseweb="tab-highlight"] {
        background: var(--sc-blue);
    }

    div[data-testid="stMetric"] {
        padding: 1rem 1.1rem;
        border: 1px solid var(--sc-border);
        border-radius: 14px;
        background: #FFFFFF;
        box-shadow: 0 4px 14px rgba(30, 41, 59, 0.035);
        transition: transform 0.2s ease, box-shadow 0.2s ease;
    }

    div[data-testid="stMetric"]:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 20px rgba(37, 99, 235, 0.08);
    }

    div[data-testid="stExpander"] {
        overflow: hidden;
        border: 1px solid var(--sc-border);
        border-radius: 14px;
        background: #FFFFFF;
    }

    div[data-testid="stFileUploader"] section {
        border: 1px dashed #93C5FD;
        border-radius: 14px;
        background: #FFFFFF;
    }

    div[data-testid="stDataFrame"] {
        overflow: hidden;
        border: 1px solid var(--sc-border);
        border-radius: 12px;
    }

    .stButton > button, .stDownloadButton > button,
    [data-testid="stFormSubmitButton"] > button {
        min-height: 2.75rem;
        padding: 0.55rem 1.15rem;
        border-radius: 12px;
        font-weight: 600;
        transition: background-color 0.2s ease, border-color 0.2s ease,
                    box-shadow 0.2s ease, transform 0.15s ease;
    }

    .stButton > button[kind="primary"],
    .stDownloadButton > button[kind="primary"],
    [data-testid="stFormSubmitButton"] > button[kind="primary"] {
        border: 1px solid var(--sc-pink);
        background: var(--sc-pink);
        color: var(--sc-pink-text);
        box-shadow: 0 4px 10px rgba(244, 114, 182, 0.18);
    }

    .stButton > button[kind="primary"]:hover,
    .stDownloadButton > button[kind="primary"]:hover,
    [data-testid="stFormSubmitButton"] > button[kind="primary"]:hover {
        border-color: var(--sc-pink-hover);
        background: var(--sc-pink-hover);
        color: #FFFFFF;
        transform: translateY(-1px);
    }

    .stButton > button:not([kind="primary"]),
    .stDownloadButton > button:not([kind="primary"]),
    [data-testid="stFormSubmitButton"] > button:not([kind="primary"]) {
        border: 1px solid #BFDBFE;
        background: var(--sc-blue-soft);
        color: var(--sc-blue-deep);
    }

    .stButton > button:active, .stDownloadButton > button:active,
    [data-testid="stFormSubmitButton"] > button:active {
        transform: scale(0.98);
    }

    .stButton > button:focus-visible, .stDownloadButton > button:focus-visible,
    [data-testid="stFormSubmitButton"] > button:focus-visible {
        outline: 3px solid rgba(59, 130, 246, 0.35);
        outline-offset: 2px;
    }

    .stButton > button:disabled, [data-testid="stFormSubmitButton"] > button:disabled {
        border-color: var(--sc-border);
        background: #F1F5F9;
        color: #94A3B8;
        box-shadow: none;
        transform: none;
    }

    [data-baseweb="select"] > div,
    [data-baseweb="input"] > div,
    [data-baseweb="textarea"] > div {
        border-radius: 10px;
    }

    @media (max-width: 640px) {
        .main .block-container {
            padding: 1.25rem 1rem 2.5rem;
        }

        .app-hero {
            min-height: 10rem;
            padding: 1.35rem;
        }

        .app-hero::after {
            top: auto;
            right: -4rem;
            bottom: -6rem;
        }

        [data-testid="stHorizontalBlock"] {
            flex-wrap: wrap;
            gap: 0.75rem;
        }

        [data-testid="column"] {
            min-width: 100% !important;
        }
    }

    @media (prefers-reduced-motion: reduce) {
        *, *::before, *::after {
            scroll-behavior: auto !important;
            transition-duration: 0.01ms !important;
        }
    }
    </style>
    <section class="app-hero">
      <div class="app-hero__copy">
        <p class="app-hero__eyebrow">Sakura Chart · Khảo sát Excel</p>
        <h1>Ghép và làm sạch <span>dữ liệu khảo sát</span></h1>
        <p class="app-hero__description">
          Xem tổng quan, đối chiếu nhiều nguồn và chuẩn bị dữ liệu khảo sát
          cho các bước phân tích tiếp theo.
        </p>
      </div>
    </section>
    """,
    unsafe_allow_html=True,
)

for state_key, initial_value in (
    ("df_raw", None),
    ("file_name", None),
    ("sheet_names", []),
    ("df_clean", None),
    ("last_result", None),
    ("report_files", None),
    ("merge_result", None),
    ("merge_audit_sheets", None),
    ("merge_audit_rows", None),
    ("merge_upload_version", 0),
    ("upload_version", 0),
):
    if state_key not in st.session_state:
        st.session_state[state_key] = initial_value

if (
    st.session_state.df_clean is not None
    and (
        st.session_state.last_result is None
        or "removed_positions" not in st.session_state.last_result
    )
):
    reset_cleaning_result()
if (
    st.session_state.merge_result is not None
    and "source_rows_removed" not in st.session_state.merge_result
):
    reset_merge_result()

tab_upload, tab_clean, tab_visualize, tab_report = st.tabs(
    [
        "Tải lên & tổng quan",
        "Làm sạch dữ liệu",
        "Trực quan hóa biểu đồ",
        "Xuất báo cáo nghiên cứu",
    ]
)

with tab_upload:
    st.subheader("Chọn file khảo sát")
    uploaded_file = st.file_uploader(
        "Chọn file Excel (.xlsx hoặc .xls)",
        type=["xlsx", "xls"],
        key="excel_upload",
        on_change=reset_uploaded_data,
        help="Ứng dụng sẽ đọc tất cả trang tính trong file.",
    )

    if uploaded_file is None:
        st.info("Vui lòng chọn file Excel để bắt đầu.")
    elif st.session_state.df_raw is None:
        if not uploaded_file.getvalue():
            st.error("File không có dữ liệu. Hãy chọn file Excel có nội dung.")
        else:
            try:
                sheets = load_excel(uploaded_file)
            except (
                ImportError,
                InvalidFileException,
                KeyError,
                OSError,
                ParseError,
                TypeError,
                ValueError,
                XLRDError,
                zipfile.BadZipFile,
            ):
                st.error(
                    "Không đọc được file. Hãy kiểm tra nội dung và chọn file "
                    "Excel .xlsx hoặc .xls hợp lệ."
                )
            else:
                st.session_state.df_raw = {
                    sheet_name: dataframe.copy()
                    for sheet_name, dataframe in sheets.items()
                }
                st.session_state.file_name = uploaded_file.name
                st.session_state.sheet_names = list(sheets)
                st.session_state.df_clean = None
                st.session_state.last_result = None

    sheets = st.session_state.df_raw
    if sheets is not None:
        st.write(f"**Tên file:** {st.session_state.file_name}")
        st.write(f"**Số trang tính:** {len(st.session_state.sheet_names)}")
        overview_metrics = st.columns(2)
        overview_metrics[0].metric("Số trang tính", len(sheets))
        overview_metrics[1].metric(
            "Tổng số dòng",
            sum(len(dataframe) for dataframe in sheets.values()),
        )

        for sheet_index, (sheet_name, dataframe) in enumerate(sheets.items()):
            with st.expander(
                f"Trang tính: {sheet_name}",
                expanded=(sheet_index == 0),
            ):
                sheet_metrics = st.columns(2)
                sheet_metrics[0].metric("Số dòng", len(dataframe))
                sheet_metrics[1].metric("Số cột", len(dataframe.columns))
                st.write("**10 dòng đầu**")
                st.markdown(
                    dataframe_to_html(dataframe.head(10)),
                    unsafe_allow_html=True,
                )

    st.divider()
    st.subheader("Ghép và đối chiếu nhiều file")
    st.caption(
        "Chọn từ hai file Excel trở lên, xác định cột mã trong từng file và "
        "xem các thông tin khác nhau trước khi tải kết quả."
    )
    merge_uploads = st.file_uploader(
        "Chọn nhiều file Excel để ghép (.xlsx hoặc .xls)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        key="merge_upload",
        on_change=reset_merge_upload,
        help="Mỗi file có thể có nhiều trang tính; hãy chọn trang cần ghép.",
    )

    if not merge_uploads:
        st.info("Chọn ít nhất hai file Excel để bắt đầu ghép.")
    else:
        merge_sources = []
        merge_load_errors = []
        for source_index, uploaded_source in enumerate(merge_uploads):
            source_name = getattr(uploaded_source, "name", f"File {source_index + 1}")
            try:
                source_sheets = load_excel(uploaded_source)
            except (
                ImportError,
                InvalidFileException,
                KeyError,
                OSError,
                ParseError,
                TypeError,
                ValueError,
                XLRDError,
                zipfile.BadZipFile,
            ):
                merge_load_errors.append(source_name)
            else:
                merge_sources.append(
                    {
                        "name": source_name,
                        "label": f"{source_name} — nguồn {source_index + 1}",
                        "sheets": source_sheets,
                    }
                )

        if merge_load_errors:
            st.error(
                "Không đọc được các file sau: "
                + ", ".join(merge_load_errors)
                + ". Hãy kiểm tra file và thử lại."
            )
        elif len(merge_sources) < 2:
            st.warning("Cần ít nhất hai file Excel hợp lệ để ghép.")
        else:
            selected_merge_frames = []
            selected_merge_keys = []
            selected_merge_names = []
            has_empty_source = False

            st.subheader("Chọn trang tính và mã định danh")
            for source_index, source in enumerate(merge_sources):
                sheet_options = list(source["sheets"])
                selected_sheet = st.selectbox(
                    f"Trang tính trong {source['name']}",
                    options=sheet_options,
                    key=f"merge_sheet_{source_index}",
                    on_change=reset_merge_result,
                )
                source_dataframe = source["sheets"][selected_sheet]
                selected_merge_names.append(source["label"])
                selected_merge_frames.append(source_dataframe)

                if len(source_dataframe.columns) == 0:
                    st.warning(
                        f"Trang “{selected_sheet}” trong file "
                        f"“{source['name']}” không có cột để ghép."
                    )
                    selected_merge_keys.append(None)
                    has_empty_source = True
                else:
                    selected_key = st.selectbox(
                        f"Cột mã định danh trong {source['name']}",
                        options=[None] + list(source_dataframe.columns),
                        format_func=lambda value: (
                            "Chọn cột mã định danh"
                            if value is None
                            else str(value)
                        ),
                        key=f"merge_key_{source_index}",
                        on_change=reset_merge_result,
                        help=(
                            "Chọn cột có cùng loại mã trong các file, ví dụ "
                            "mã người trả lời."
                        ),
                    )
                    selected_merge_keys.append(selected_key)

            st.subheader("Cách ghép và xử lý thông tin khác nhau")
            join_type = st.selectbox(
                "Cách ghép các file",
                options=["inner", "left", "outer"],
                format_func=lambda value: {
                    "inner": "Chỉ giữ mã có trong tất cả file",
                    "left": "Giữ tất cả mã trong file đầu tiên",
                    "outer": "Giữ mọi mã xuất hiện trong các file",
                }[value],
                key="merge_join_type",
                on_change=reset_merge_result,
            )
            duplicate_keep = st.selectbox(
                "Khi một mã bị lặp trong cùng file",
                options=["manual", "first", "last"],
                format_func=lambda value: {
                    "manual": "Xem từng nhóm và tự chọn dòng đáng tin hơn",
                    "first": "Giữ dòng xuất hiện đầu tiên",
                    "last": "Giữ dòng xuất hiện cuối cùng",
                }[value],
                key="merge_duplicate_keep",
                on_change=reset_merge_result,
            )
            conflict_strategy = st.selectbox(
                "Khi cùng mã có thông tin khác nhau",
                options=["drop_conflicts", "prefer_primary"],
                format_func=lambda value: (
                    "Loại các dòng có thông tin mâu thuẫn"
                    if value == "drop_conflicts"
                    else "Ưu tiên nguồn chính; nếu trống thì lấy nguồn khác"
                ),
                key="merge_conflict_strategy",
                on_change=reset_merge_result,
                help=(
                    "Chọn nguồn chính thống bên dưới. Nếu ưu tiên nguồn "
                    "chính, các ô trống sẽ được bổ sung từ nguồn còn lại."
                ),
            )
            primary_index = st.selectbox(
                "Nguồn dữ liệu chính thống",
                options=list(range(len(merge_sources))),
                format_func=lambda value: merge_sources[value]["label"],
                key="merge_primary_source",
                on_change=reset_merge_result,
            )

            duplicate_selections = {}
            manual_review_complete = True
            if duplicate_keep == "manual" and not has_empty_source:
                st.subheader("Đối chiếu các mã bị lặp")
                for source_index, (source, dataframe, key_column) in enumerate(
                    zip(merge_sources, selected_merge_frames, selected_merge_keys)
                ):
                    if key_column is None:
                        manual_review_complete = False
                        continue
                    try:
                        duplicate_groups = find_duplicate_records(
                            dataframe, key_column
                        )
                    except ValueError as error:
                        st.warning(f"{source['name']}: {error}")
                        manual_review_complete = False
                        continue

                    if not duplicate_groups:
                        st.caption(
                            f"{source['name']}: không phát hiện mã bị lặp."
                        )
                        continue

                    source_selections = {}
                    duplicate_selections[source_index] = source_selections
                    for duplicate_group in duplicate_groups:
                        identifier = duplicate_group["id"]
                        row_positions = duplicate_group["positions"]
                        with st.expander(
                            f"{source['name']} — mã “{identifier}” "
                            f"({len(row_positions)} dòng)"
                        ):
                            preview = dataframe.iloc[row_positions].copy()
                            row_number_column = "Dòng Excel"
                            while row_number_column in preview.columns:
                                row_number_column += "_"
                            preview.insert(
                                0,
                                row_number_column,
                                [position + 2 for position in row_positions],
                            )
                            st.dataframe(
                                preview,
                                use_container_width=True,
                                hide_index=True,
                            )
                            selected_position = st.radio(
                                "Chọn dòng cần giữ lại",
                                options=[None] + row_positions,
                                format_func=lambda value: (
                                    "Chọn một dòng"
                                    if value is None
                                    else f"Dòng Excel {value + 2}"
                                ),
                                key=(
                                    f"merge_duplicate_"
                                    f"{st.session_state.merge_upload_version}_"
                                    f"{source_index}_{selected_sheet}_"
                                    f"{key_column!r}_{identifier!r}"
                                ),
                                on_change=reset_merge_result,
                            )
                            if selected_position is None:
                                manual_review_complete = False
                            else:
                                source_selections[identifier] = selected_position

            if any(key is None for key in selected_merge_keys):
                st.warning("Hãy chọn cột mã định danh cho từng file.")
            can_merge = (
                not has_empty_source
                and all(key is not None for key in selected_merge_keys)
                and manual_review_complete
            )
            if st.button(
                "Ghép và kiểm tra dữ liệu",
                type="primary",
                disabled=not can_merge,
                use_container_width=True,
            ):
                try:
                    merge_result = merge_datasets(
                        selected_merge_frames,
                        selected_merge_keys,
                        source_names=selected_merge_names,
                        join_type=join_type,
                        duplicate_keep=duplicate_keep,
                        conflict_strategy=conflict_strategy,
                        primary_index=primary_index,
                        duplicate_selections=duplicate_selections,
                    )
                except (TypeError, ValueError) as error:
                    st.error(f"Không thể ghép dữ liệu: {error}")
                else:
                    st.session_state.merge_result = merge_result
                    st.session_state.report_files = None
                    st.session_state.merge_audit_sheets = {
                        f"Nguon_{source_index + 1}": dataframe.copy()
                        for source_index, dataframe in enumerate(
                            selected_merge_frames
                        )
                    }
                    st.session_state.merge_audit_rows = {
                        f"Nguon_{source_index + 1}": removed_positions
                        for source_index, removed_positions in enumerate(
                            merge_result["source_rows_removed"]
                        )
                    }
                    st.success("Đã ghép và kiểm tra các file đã chọn.")

    if st.session_state.merge_result is not None:
        merge_result = st.session_state.merge_result
        st.subheader("Báo cáo ghép dữ liệu")
        source_summary = pd.DataFrame(
            {
                "File nguồn": merge_result["source_names"],
                "Số dòng ban đầu": merge_result["rows_before"],
                "Mã trùng đã loại": merge_result["duplicates_removed"],
                "Số dòng sau khi bỏ mã trùng": merge_result[
                    "rows_after_deduplication"
                ],
            }
        )
        st.dataframe(source_summary, use_container_width=True, hide_index=True)

        merge_metrics = st.columns(3)
        merge_metrics[0].metric(
            "Tổng dòng ban đầu",
            sum(merge_result["rows_before"]),
        )
        merge_metrics[1].metric(
            "Dòng nguồn không dùng",
            sum(len(rows) for rows in merge_result["source_rows_removed"]),
        )
        merge_metrics[2].metric(
            "Dòng sau khi ghép",
            merge_result["rows_after_merge"],
        )
        merge_metrics = st.columns(3)
        merge_metrics[0].metric(
            "Mã trùng đã loại",
            sum(merge_result["duplicates_removed"]),
        )
        merge_metrics[1].metric(
            "Dòng có mâu thuẫn",
            merge_result["rows_with_conflicts"],
        )
        merge_metrics[2].metric(
            "Dòng trong file kết quả",
            len(merge_result["dataframe"]),
        )
        st.caption(
            "Số dòng sau khi ghép là trước khi áp dụng cách xử lý mâu thuẫn. "
            "“Dòng nguồn không dùng” được tính riêng theo từng file nguồn. "
            f"Số cặp giá trị khác nhau: {merge_result['conflict_count']}."
        )

        if merge_result["conflict_count"]:
            st.warning("Đã tìm thấy các mã có thông tin khác nhau giữa các file.")
            if merge_result["conflict_strategy"] == "drop_conflicts":
                st.info(
                    "Các dòng có mâu thuẫn đã bị loại khỏi kết quả tải xuống."
                )
            else:
                st.info(
                    "Kết quả ưu tiên dữ liệu từ "
                    f"“{merge_result['primary_source']}”; nếu nguồn này trống, "
                    "ứng dụng lấy giá trị có sẵn từ nguồn khác."
                )
        else:
            st.success("Không tìm thấy thông tin mâu thuẫn giữa các file.")

        export_columns = st.columns(2)
        try:
            merged_excel = to_excel_bytes(
                {"DuLieuDaGhep": merge_result["dataframe"]}
            )
        except (ImportError, OSError, TypeError, ValueError):
            st.error("Không tạo được file Excel đã ghép. Hãy thử lại.")
        else:
            export_columns[0].download_button(
                "Tải file Excel đã ghép",
                data=merged_excel,
                file_name="du_lieu_da_ghep.xlsx",
                type="primary",
                use_container_width=True,
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                key="merge_download",
            )

        if (
            st.session_state.merge_audit_sheets is not None
            and st.session_state.merge_audit_rows is not None
        ):
            try:
                merge_audit_excel = to_excel_bytes(
                    st.session_state.merge_audit_sheets,
                    highlighted_rows=st.session_state.merge_audit_rows,
                )
            except (ImportError, OSError, TypeError, ValueError):
                st.error(
                    "Không tạo được file đối chiếu dòng bị loại. "
                    "Hãy thử lại."
                )
            else:
                export_columns[1].download_button(
                    "Tải file nguồn đối chiếu (tô đỏ dòng bị loại)",
                    data=merge_audit_excel,
                    file_name="doi_chieu_ghep_du_lieu.xlsx",
                    use_container_width=True,
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                    key="merge_audit_download",
                )

        if merge_result["conflict_count"]:
            st.dataframe(
                merge_result["conflicts"],
                use_container_width=True,
                hide_index=True,
            )

        st.write("**10 dòng đầu của kết quả**")
        st.markdown(
            dataframe_to_html(merge_result["dataframe"].head(10)),
            unsafe_allow_html=True,
        )

with tab_clean:
    st.subheader("Chọn trang tính và cách làm sạch")
    raw_sheets = st.session_state.df_raw
    if raw_sheets is None:
        st.info("Tải file Excel lên ở tab “Tải lên & tổng quan” để bắt đầu.")
    else:
        sheet_names = list(raw_sheets)
        widget_prefix = f"workbook_{st.session_state.upload_version}"
        selected_sheets = st.multiselect(
            "Trang tính cần làm sạch",
            options=sheet_names,
            default=sheet_names,
            key=f"{widget_prefix}_selected_sheets",
            on_change=reset_cleaning_result,
            help="Trang không chọn sẽ được giữ nguyên trong file tải xuống.",
        )
        selected_sheet_names = set(selected_sheets)
        question_columns_by_sheet = {}
        reverse_pairs_by_sheet = {}
        pair_errors = []

        if not selected_sheets:
            st.warning("Hãy chọn ít nhất một trang tính cần làm sạch.")
        else:
            st.caption(
                "Các thao tác chỉ áp dụng cho trang đã chọn. Trang khác được giữ "
                "nguyên trong file tải xuống."
            )
            st.subheader("Chọn câu hỏi để sàng lọc")
            for sheet_index, sheet_name in enumerate(sheet_names):
                if sheet_name not in selected_sheet_names:
                    continue
                dataframe = raw_sheets[sheet_name]
                columns = list(dataframe.columns)
                with st.expander(f"Câu hỏi của trang tính: {sheet_name}"):
                    question_key = f"{widget_prefix}_questions_{sheet_index}"
                    chosen_columns = st.multiselect(
                        "Chọn các cột chứa câu hỏi khảo sát",
                        options=columns,
                        key=question_key,
                        on_change=reset_question_setup,
                        args=(widget_prefix, sheet_index, max(len(columns), 1)),
                        help=(
                            "Chỉ chọn câu hỏi khảo sát; không chọn mã phiếu, tuổi "
                            "hoặc thông tin khác."
                        ),
                    )
                    question_columns = [
                        column for column in columns if column in chosen_columns
                    ]
                    question_columns_by_sheet[sheet_name] = question_columns

                    pairs = []
                    if len(question_columns) >= 2:
                        st.caption(
                            "Với câu thuận/nghịch: chọn cặp câu tương ứng. "
                            "Quy tắc dùng thang điểm 1–5; mức cao là 4 hoặc 5."
                        )
                        pair_count = st.number_input(
                            "Số cặp câu thuận/nghịch cần kiểm tra",
                            min_value=0,
                            max_value=max(len(columns), 1),
                            value=0,
                            step=1,
                            key=f"{widget_prefix}_pair_count_{sheet_index}",
                            on_change=reset_cleaning_result,
                        )
                        for pair_index in range(int(pair_count)):
                            positive_column, reverse_column = st.columns(2)
                            with positive_column:
                                positive = st.selectbox(
                                    f"Cặp {pair_index + 1} — câu thuận",
                                    options=[None] + question_columns,
                                    format_func=lambda value: (
                                        "Chọn cột" if value is None else str(value)
                                    ),
                                    key=(
                                        f"{widget_prefix}_positive_"
                                        f"{sheet_index}_{pair_index}"
                                    ),
                                    on_change=reset_cleaning_result,
                                )
                            with reverse_column:
                                reverse = st.selectbox(
                                    f"Cặp {pair_index + 1} — câu nghịch",
                                    options=[None] + question_columns,
                                    format_func=lambda value: (
                                        "Chọn cột" if value is None else str(value)
                                    ),
                                    key=(
                                        f"{widget_prefix}_reverse_"
                                        f"{sheet_index}_{pair_index}"
                                    ),
                                    on_change=reset_cleaning_result,
                                )
                            if positive is None or reverse is None:
                                pair_errors.append(
                                    f"Trang tính “{sheet_name}”: hãy chọn cả câu "
                                    "thuận và câu nghịch cho từng cặp."
                                )
                            elif positive == reverse:
                                pair_errors.append(
                                    f"Trang tính “{sheet_name}”: câu thuận và "
                                    "câu nghịch trong một cặp phải là hai cột khác nhau."
                                )
                            else:
                                pairs.append((positive, reverse))
                    else:
                        st.info(
                            "Hãy chọn ít nhất hai cột câu hỏi để khai báo cặp "
                            "câu thuận/nghịch."
                        )
                    reverse_pairs_by_sheet[sheet_name] = pairs

            for error in pair_errors:
                st.warning(error)

            method = st.radio(
                "Cách xử lý ô trống",
                options=["mean", "median", "mode", "drop"],
                format_func=lambda value: {
                    "mean": "Mean — điền số trung bình (chỉ cột số)",
                    "median": "Median — điền số ở giữa (chỉ cột số)",
                    "mode": "Mode — điền giá trị xuất hiện nhiều nhất",
                    "drop": "Xóa dòng có ít nhất một ô trống",
                }[value],
                key=f"{widget_prefix}_missing_method",
                on_change=reset_fill_column_choices,
                args=(widget_prefix, len(sheet_names)),
            )
            st.caption(
                "Mode mặc định chỉ chọn cột số; có thể chọn thêm cột văn bản. "
                "Xóa dòng mặc định xét mọi cột."
            )
            fill_columns_by_sheet = {}
            iqr_columns_by_sheet = {}
            for sheet_index, sheet_name in enumerate(sheet_names):
                if sheet_name not in selected_sheet_names:
                    continue
                dataframe = raw_sheets[sheet_name]
                numeric_columns = get_numeric_columns(dataframe)
                default_fill_columns = (
                    list(dataframe.columns)
                    if method == "drop"
                    else numeric_columns
                )
                fill_columns_by_sheet[sheet_name] = st.multiselect(
                    f"Cột xử lý ô trống — {sheet_name}",
                    options=list(dataframe.columns),
                    default=default_fill_columns,
                    key=f"{widget_prefix}_fill_columns_{sheet_index}",
                    on_change=reset_cleaning_result,
                )

            filter_outliers = st.checkbox(
                "Loại giá trị bất thường (IQR)",
                key=f"{widget_prefix}_filter_outliers",
                on_change=reset_cleaning_result,
                help=(
                    "Tìm khoảng chứa phần lớn số liệu rồi loại dòng có số nằm "
                    "ngoài khoảng. k nhỏ hơn thường lọc nhiều dòng hơn."
                ),
            )
            iqr_factor = st.number_input(
                "Hệ số k",
                min_value=0.5,
                max_value=5.0,
                value=1.5,
                step=0.1,
                disabled=not filter_outliers,
                key=f"{widget_prefix}_iqr_factor",
                on_change=reset_cleaning_result,
            )
            if filter_outliers:
                st.caption(
                    "Chỉ chọn cột số để lọc. Mặc định là các câu hỏi dạng số "
                    "đã chọn ở phần sàng lọc; hãy bỏ mã phiếu hoặc tuổi nếu "
                    "không muốn dùng chúng để xác định ngoại lai."
                )
                for sheet_index, sheet_name in enumerate(sheet_names):
                    if sheet_name not in selected_sheet_names:
                        continue
                    dataframe = raw_sheets[sheet_name]
                    numeric_columns = get_numeric_columns(dataframe)
                    default_iqr_columns = [
                        column
                        for column in question_columns_by_sheet[sheet_name]
                        if column in numeric_columns
                    ]
                    iqr_columns_by_sheet[sheet_name] = st.multiselect(
                        f"Cột số dùng cho IQR — {sheet_name}",
                        options=numeric_columns,
                        default=default_iqr_columns,
                        key=f"{widget_prefix}_iqr_columns_{sheet_index}",
                        on_change=reset_cleaning_result,
                    )
            else:
                iqr_columns_by_sheet = {
                    sheet_name: []
                    for sheet_name in selected_sheets
                }

            with st.form("cleaning_options"):
                st.subheader("Sàng lọc phiếu trả lời")
                detect_straightlining = st.checkbox(
                    "Loại phiếu có cùng một đáp án cho các câu đã trả lời",
                    key=f"{widget_prefix}_detect_straightlining",
                    help=(
                        "Bỏ qua câu trống; cần ít nhất hai câu có trả lời và "
                        "các đáp án đó phải giống nhau."
                    ),
                )
                detect_patterns = st.checkbox(
                    "Loại phiếu có chuỗi câu trả lời lặp",
                    key=f"{widget_prefix}_detect_patterns",
                    help=(
                        "Cả chuỗi câu đã chọn phải có trả lời và một chu kỳ dài "
                        "từ 2 trở lên phải lặp liên tiếp ít nhất 3 lần."
                    ),
                )
                detect_reverse_conflicts = st.checkbox(
                    "Loại phiếu có điểm cao giống nhau ở câu thuận/nghịch",
                    key=f"{widget_prefix}_detect_reverse_conflicts",
                    help=(
                        "Dùng các cặp đã chọn phía trên; đánh dấu nếu có ít nhất "
                        "một cặp cùng điểm 4 hoặc 5 trên thang 1–5."
                    ),
                )
                st.caption(
                    "Sàng lọc diễn ra trên dữ liệu gốc trước khi điền ô trống "
                    "và lọc IQR."
                )
                preview_iqr = st.form_submit_button(
                    "Xem trước số dòng IQR sẽ loại",
                    disabled=bool(pair_errors and detect_reverse_conflicts),
                    use_container_width=True,
                )
                apply_cleaning = st.form_submit_button(
                    "Làm sạch dữ liệu",
                    type="primary",
                    disabled=bool(pair_errors and detect_reverse_conflicts),
                    use_container_width=True,
                )

            if preview_iqr:
                if not filter_outliers:
                    st.info("Bật lọc IQR để xem trước số dòng bị loại.")
                else:
                    preview_rows = []
                    for sheet_name in selected_sheets:
                        dataframe = raw_sheets[sheet_name]
                        screened, _ = remove_response_bias(
                            dataframe,
                            question_columns_by_sheet[sheet_name],
                            reverse_pairs=reverse_pairs_by_sheet[sheet_name],
                            detect_straightlining=detect_straightlining,
                            detect_patterns=detect_patterns,
                            detect_reverse_conflicts=detect_reverse_conflicts,
                        )
                        filled, _ = fill_missing(
                            screened,
                            method,
                            columns=fill_columns_by_sheet[sheet_name],
                        )
                        iqr_columns = iqr_columns_by_sheet[sheet_name]
                        preview = summarize_iqr_outliers(
                            filled,
                            iqr_factor,
                            columns=iqr_columns,
                        )
                        preview_rows.append(
                            {
                                "Trang tính": sheet_name,
                                "Dòng trước IQR": len(filled),
                                "Dòng IQR dự kiến loại": preview["rows_to_remove"],
                                "Cột có IQR = 0": ", ".join(
                                    map(str, preview["zero_iqr_columns"])
                                )
                                or "Không",
                            }
                        )
                    st.dataframe(
                        pd.DataFrame(preview_rows),
                        use_container_width=True,
                        hide_index=True,
                    )
                    st.caption(
                        "Tổng số dòng IQR dự kiến loại: "
                        f"{sum(row['Dòng IQR dự kiến loại'] for row in preview_rows)}"
                    )
                    for row in preview_rows:
                        if row["Cột có IQR = 0"] != "Không":
                            st.warning(
                                f"Trang tính “{row['Trang tính']}” có IQR bằng "
                                f"0 ở cột: {row['Cột có IQR = 0']}. Với quy tắc "
                                "hiện tại, mọi giá trị khác ngưỡng đều có thể "
                                "bị loại; hãy kiểm tra lựa chọn cột và dữ liệu."
                            )

            if apply_cleaning and pair_errors and detect_reverse_conflicts:
                st.error(
                    "Hãy chọn đúng hai cột khác nhau cho từng cặp câu thuận/"
                    "nghịch trước khi bật quy tắc này."
                )
                apply_cleaning = False

            if apply_cleaning:
                cleaned_sheets = {}
                sheet_results = {}
                warnings = []
                selected_missing_before = sum(
                    int(raw_sheets[sheet_name].isna().sum().sum())
                    for sheet_name in selected_sheets
                )

                for sheet_name, dataframe in raw_sheets.items():
                    if sheet_name not in selected_sheet_names:
                        cleaned_sheets[sheet_name] = dataframe.copy()
                        sheet_results[sheet_name] = {
                            "selected": False,
                            "rows_before": len(dataframe),
                            "rows_after": len(dataframe),
                            "bias_removed": 0,
                            "bias_by_reason": {
                                "straightlining": 0,
                                "repeated_pattern": 0,
                                "reverse_conflict": 0,
                            },
                            "missing_removed": 0,
                            "filled_cells": 0,
                            "outliers_removed": 0,
                            "removed_positions": [],
                            "processing_config": None,
                        }
                        continue

                    audit_marker = "__sakura_audit_row__"
                    while audit_marker in dataframe.columns:
                        audit_marker += "_"
                    tracked_dataframe = dataframe.copy()
                    tracked_dataframe[audit_marker] = pd.array(
                        [str(position) for position in range(len(dataframe))],
                        dtype="string",
                    )

                    question_columns = question_columns_by_sheet[sheet_name]
                    reverse_pairs = reverse_pairs_by_sheet[sheet_name]
                    fill_columns = fill_columns_by_sheet[sheet_name]
                    iqr_columns = iqr_columns_by_sheet[sheet_name]
                    if detect_straightlining and len(question_columns) < 2:
                        warnings.append(
                            f"Trang tính “{sheet_name}”: cần chọn ít nhất hai cột "
                            "câu hỏi để kiểm tra đáp án đồng loạt."
                        )
                    if detect_patterns and len(question_columns) < 6:
                        warnings.append(
                            f"Trang tính “{sheet_name}”: cần chọn ít nhất sáu cột "
                            "câu hỏi để kiểm tra chuỗi lặp đủ ba lần."
                        )
                    if detect_reverse_conflicts and not reverse_pairs:
                        warnings.append(
                            f"Trang tính “{sheet_name}”: chưa chọn cặp câu thuận/"
                            "nghịch nên đã bỏ qua quy tắc này."
                        )

                    screened, bias_by_reason = remove_response_bias(
                        tracked_dataframe,
                        question_columns,
                        reverse_pairs=reverse_pairs,
                        detect_straightlining=detect_straightlining,
                        detect_patterns=detect_patterns,
                        detect_reverse_conflicts=detect_reverse_conflicts,
                    )
                    bias_removed = len(dataframe) - len(screened)
                    missing_before_fill = int(screened.isna().sum().sum())
                    fractional_columns = fractional_imputation_columns(
                        screened,
                        method,
                        columns=fill_columns,
                    )
                    if fractional_columns:
                        warnings.append(
                            f"Trang tính “{sheet_name}”: Mean/Median có thể tạo "
                            "điểm thập phân trong cột dạng số nguyên: "
                            + ", ".join(map(str, fractional_columns))
                            + ". Kiểm tra thang điểm trước khi sử dụng."
                        )
                    cleaned, skipped_columns = fill_missing(
                        screened,
                        method,
                        columns=fill_columns,
                    )
                    missing_removed = len(screened) - len(cleaned)
                    filled_cells = (
                        max(
                            missing_before_fill
                            - int(cleaned.isna().sum().sum()),
                            0,
                        )
                        if method != "drop"
                        else 0
                    )

                    empty_columns = [
                        column
                        for column in skipped_columns
                        if column in screened.columns
                        and screened[column].isna().all()
                    ]
                    non_numeric_columns = [
                        column
                        for column in skipped_columns
                        if column not in empty_columns
                    ]
                    if non_numeric_columns and method in ("mean", "median"):
                        warnings.append(
                            f"Trang tính “{sheet_name}”: Mean và Median chỉ dùng "
                            "cho cột số; đã bỏ qua cột "
                            + ", ".join(map(str, non_numeric_columns))
                            + "."
                        )
                    if empty_columns:
                        if method == "drop":
                            warnings.append(
                                f"Trang tính “{sheet_name}” có cột trống hoàn "
                                "toàn: "
                                + ", ".join(map(str, empty_columns))
                                + ". Xóa dòng có thể làm kết quả không còn dòng nào."
                            )
                        else:
                            warnings.append(
                                f"Trang tính “{sheet_name}” có cột trống hoàn "
                                "toàn nên không thể điền: "
                                + ", ".join(map(str, empty_columns))
                                + "."
                            )

                    numeric_fill_columns = [
                        column
                        for column in fill_columns
                        if column in get_numeric_columns(cleaned)
                    ]
                    if method in ("mean", "median") and not numeric_fill_columns:
                        warnings.append(
                            f"Trang tính “{sheet_name}”: chưa chọn cột số để điền "
                            "theo cách đã chọn."
                        )

                    outliers_removed = 0
                    if filter_outliers:
                        if not iqr_columns:
                            warnings.append(
                                f"Trang tính “{sheet_name}”: chưa chọn cột số để "
                                "lọc giá trị bất thường."
                            )
                        else:
                            iqr_preview = summarize_iqr_outliers(
                                cleaned,
                                iqr_factor,
                                columns=iqr_columns,
                            )
                            if iqr_preview["zero_iqr_columns"]:
                                warnings.append(
                                    f"Trang tính “{sheet_name}” có IQR bằng 0 ở "
                                    "cột: "
                                    + ", ".join(
                                        map(str, iqr_preview["zero_iqr_columns"])
                                    )
                                    + ". Kiểm tra kết quả lọc trước khi sử dụng."
                                )
                            cleaned, outliers_removed = remove_outliers_iqr(
                                cleaned,
                                iqr_factor,
                                columns=iqr_columns,
                            )

                    retained_positions = {
                        int(position)
                        for position in cleaned[audit_marker].dropna()
                    }
                    removed_positions = sorted(
                        set(range(len(dataframe))) - retained_positions
                    )
                    cleaned = cleaned.drop(columns=[audit_marker])
                    cleaned_sheets[sheet_name] = cleaned
                    sheet_results[sheet_name] = {
                        "selected": True,
                        "rows_before": len(dataframe),
                        "rows_after": len(cleaned),
                        "bias_removed": bias_removed,
                        "bias_by_reason": bias_by_reason,
                        "missing_removed": missing_removed,
                        "filled_cells": filled_cells,
                        "outliers_removed": outliers_removed,
                        "removed_positions": removed_positions,
                        "processing_config": {
                            "question_columns": list(question_columns),
                            "reverse_pairs": [list(pair) for pair in reverse_pairs],
                            "screening_rules": {
                                "straightlining": detect_straightlining,
                                "repeated_pattern": detect_patterns,
                                "reverse_conflicts": detect_reverse_conflicts,
                            },
                            "missing_method": method,
                            "fill_columns": list(fill_columns),
                            "filter_outliers": filter_outliers,
                            "iqr_factor": float(iqr_factor),
                            "iqr_columns": list(iqr_columns),
                        },
                    }

                for warning in warnings:
                    st.warning(warning)

                st.session_state.df_clean = cleaned_sheets
                st.session_state.report_files = None
                st.session_state.last_result = {
                    "rows_before": sum(
                        result["rows_before"] for result in sheet_results.values()
                    ),
                    "rows_after": sum(
                        result["rows_after"] for result in sheet_results.values()
                    ),
                    "bias_removed": sum(
                        result["bias_removed"] for result in sheet_results.values()
                    ),
                    "missing_removed": sum(
                        result["missing_removed"] for result in sheet_results.values()
                    ),
                    "bias_by_reason": {
                        rule: sum(
                            result["bias_by_reason"][rule]
                            for result in sheet_results.values()
                        )
                        for rule in (
                            "straightlining",
                            "repeated_pattern",
                            "reverse_conflict",
                        )
                    },
                    "filled_cells": sum(
                        result["filled_cells"] for result in sheet_results.values()
                    ),
                    "outliers_removed": sum(
                        result["outliers_removed"] for result in sheet_results.values()
                    ),
                    "removed_positions": {
                        sheet_name: sheet_result["removed_positions"]
                        for sheet_name, sheet_result in sheet_results.items()
                    },
                    "by_sheet": sheet_results,
                }
                if selected_missing_before == 0:
                    if sum(len(raw_sheets[name]) for name in selected_sheets) == 0:
                        st.warning(
                            "Các trang được chọn chưa có dòng dữ liệu; ứng dụng "
                            "vẫn giữ các trang khi tải file xuống."
                        )
                    else:
                        st.info(
                            "Các trang được chọn không có ô trống; bạn vẫn có thể "
                            "dùng sàng lọc và lọc giá trị bất thường."
                        )
                st.success(
                    "Đã làm sạch các trang được chọn từ dữ liệu gốc; những trang "
                    "còn lại được giữ nguyên."
                )

        if st.session_state.df_clean is not None:
            result = st.session_state.last_result
            st.subheader("Kết quả toàn file")
            retention_rate = (
                result["rows_after"] / result["rows_before"] * 100
                if result["rows_before"]
                else 0
            )
            total_metrics = st.columns(4)
            total_metrics[0].metric("Tổng số dòng trước", result["rows_before"])
            total_metrics[1].metric("Tổng số dòng sau", result["rows_after"])
            total_metrics[2].metric(
                "Tổng dòng bị loại",
                result["rows_before"] - result["rows_after"],
            )
            total_metrics[3].metric("Tỉ lệ giữ lại", f"{retention_rate:.1f}%")
            detail_metrics = st.columns(4)
            detail_metrics[0].metric("Phiếu bị lọc", result["bias_removed"])
            detail_metrics[1].metric(
                "Dòng thiếu dữ liệu đã xóa",
                result["missing_removed"],
            )
            detail_metrics[2].metric(
                "Dòng ngoại lai đã xóa",
                result["outliers_removed"],
            )
            detail_metrics[3].metric(
                "Ô trống đã điền",
                result["filled_cells"],
            )
            st.caption(
                "Lượt đánh dấu theo quy tắc (một phiếu có thể được tính ở nhiều "
                "quy tắc): "
                f"đáp án đồng loạt {result['bias_by_reason']['straightlining']}, "
                f"chuỗi lặp {result['bias_by_reason']['repeated_pattern']}, "
                "câu thuận/nghịch "
                f"{result['bias_by_reason']['reverse_conflict']}."
            )

            export_columns = st.columns(2)
            try:
                excel_data = to_excel_bytes(st.session_state.df_clean)
            except (ImportError, OSError, TypeError, ValueError):
                st.error(
                    "Không tạo được file Excel đã làm sạch. "
                    "Hãy thử làm sạch dữ liệu lại."
                )
            else:
                export_columns[0].download_button(
                    "Tải file Excel đã làm sạch",
                    data=excel_data,
                    file_name="du_lieu_da_lam_sach.xlsx",
                    type="primary",
                    use_container_width=True,
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                    key="clean_download",
                )

            try:
                audit_excel = to_excel_bytes(
                    raw_sheets,
                    highlighted_rows=result["removed_positions"],
                )
            except (ImportError, OSError, TypeError, ValueError):
                st.error(
                    "Không tạo được file đối chiếu dòng bị loại. "
                    "Hãy thử lại."
                )
            else:
                export_columns[1].download_button(
                    "Tải file gốc đối chiếu (tô đỏ dòng bị loại)",
                    data=audit_excel,
                    file_name="doi_chieu_lam_sach_du_lieu.xlsx",
                    use_container_width=True,
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                    key="clean_audit_download",
                )

            for sheet_name, dataframe in st.session_state.df_clean.items():
                sheet_result = result["by_sheet"][sheet_name]
                with st.expander(f"Kết quả trang tính: {sheet_name}"):
                    if not sheet_result["selected"]:
                        st.info("Trang này không được chọn nên được giữ nguyên.")
                    st.write(
                        f"Số dòng trước: {sheet_result['rows_before']} · "
                        f"Số dòng sau: {sheet_result['rows_after']} · "
                        f"Phiếu bị loại: {sheet_result['bias_removed']} · "
                        f"Dòng thiếu đã xóa: {sheet_result['missing_removed']} · "
                        f"Số ô đã điền: {sheet_result['filled_cells']} · "
                        "Số dòng ngoại lai đã loại: "
                        f"{sheet_result['outliers_removed']}"
                    )
                    st.caption(
                        "Lượt đánh dấu — đáp án đồng loạt: "
                        f"{sheet_result['bias_by_reason']['straightlining']} · "
                        "chuỗi lặp: "
                        f"{sheet_result['bias_by_reason']['repeated_pattern']} · "
                        "câu thuận/nghịch: "
                        f"{sheet_result['bias_by_reason']['reverse_conflict']}"
                    )
                    st.markdown(
                        dataframe_to_html(dataframe.head(10)),
                        unsafe_allow_html=True,
                    )

with tab_visualize:
    st.subheader("Trực quan hóa biểu đồ")
    analysis_sources = get_analysis_sources()
    if not analysis_sources:
        st.info("Tải lên, ghép hoặc làm sạch dữ liệu trước khi vẽ biểu đồ.")
    else:
        source_key = st.selectbox(
            "Nguồn dữ liệu",
            options=list(analysis_sources),
            format_func=lambda key: analysis_sources[key][0],
            key="visualization_source",
        )
        source_label, source_sheets = analysis_sources[source_key]
        sheet_name = st.selectbox(
            "Trang tính",
            options=list(source_sheets),
            key="visualization_sheet",
        )
        dataframe = source_sheets[sheet_name]
        st.caption(
            f"Nguồn: {source_label} · Trang tính: {sheet_name} · "
            f"{len(dataframe):,} dòng"
        )

        if dataframe.columns.has_duplicates:
            st.error(
                "Trang tính có tên cột bị lặp; hãy sửa tiêu đề cột trước khi "
                "vẽ biểu đồ."
            )
        elif dataframe.empty or len(dataframe.columns) == 0:
            st.info("Trang tính chưa có dữ liệu để vẽ biểu đồ.")
        else:
            numeric_columns = get_numeric_columns(dataframe)
            st.markdown("#### Phân phối và ngoại lai")
            if not numeric_columns:
                st.info("Trang tính này không có biến định lượng để vẽ.")
            else:
                distribution_column = st.selectbox(
                    "Chọn biến định lượng",
                    options=numeric_columns,
                    key="visualization_distribution_column",
                )
                try:
                    distribution_figure = create_distribution_figure(
                        dataframe, distribution_column
                    )
                except ValueError as error:
                    st.warning(str(error))
                else:
                    render_chart_download(
                        distribution_figure,
                        "biểu đồ phân phối",
                        "phan_phoi",
                    )

            st.markdown("#### Ma trận tương quan")
            default_correlation_columns = get_default_analysis_columns(
                source_key,
                sheet_name,
                numeric_columns,
            )
            correlation_columns = st.multiselect(
                "Biến đưa vào ma trận tương quan",
                options=numeric_columns,
                default=default_correlation_columns,
                key=f"visualization_correlation_columns_{source_key}_{sheet_name}",
                help=(
                    "Chọn câu hỏi hoặc biến nghiên cứu; bỏ mã định danh, tuổi "
                    "hay cột số không cần phân tích."
                ),
            )
            correlation_method = st.selectbox(
                "Phương pháp tính tương quan",
                options=["pearson", "spearman"],
                format_func=lambda method: method.capitalize(),
                key="visualization_correlation_method",
            )
            try:
                correlation_figure = create_correlation_figure(
                    dataframe,
                    correlation_method,
                    columns=correlation_columns,
                )
            except ValueError as error:
                st.info(str(error))
            else:
                render_chart_download(
                    correlation_figure,
                    f"heatmap {correlation_method}",
                    f"tuong_quan_{correlation_method}",
                )

            st.markdown("#### Biểu đồ nhân khẩu học")
            demographic_column = st.selectbox(
                "Chọn biến phân loại",
                options=list(dataframe.columns),
                key="visualization_demographic_column",
            )
            demographic_type = st.selectbox(
                "Kiểu biểu đồ",
                options=["bar", "pie"],
                format_func=lambda kind: (
                    "Biểu đồ cột" if kind == "bar" else "Biểu đồ tròn"
                ),
                key="visualization_demographic_type",
            )
            try:
                demographic_figure = create_demographic_figure(
                    dataframe, demographic_column, demographic_type
                )
            except ValueError as error:
                st.warning(str(error))
            else:
                render_chart_download(
                    demographic_figure,
                    "biểu đồ nhân khẩu học",
                    "nhan_khau_hoc",
                )

with tab_report:
    st.subheader("Xuất báo cáo nghiên cứu")
    report_sources = get_analysis_sources()
    if not report_sources:
        st.info("Tải lên, ghép hoặc làm sạch dữ liệu trước khi lập báo cáo.")
    else:
        report_source_key = st.selectbox(
            "Nguồn dữ liệu cho báo cáo",
            options=list(report_sources),
            format_func=lambda key: report_sources[key][0],
            key="report_source",
            on_change=reset_report_result,
        )
        report_source_label, report_sheets = report_sources[report_source_key]
        report_sheet_name = st.selectbox(
            "Trang tính đưa vào báo cáo",
            options=list(report_sheets),
            key="report_sheet",
            on_change=reset_report_result,
        )
        report_dataframe = report_sheets[report_sheet_name]

        if report_dataframe.columns.has_duplicates:
            report_numeric_columns = []
            report_columns_error = (
                "Trang tính có tên cột bị lặp; hãy sửa tiêu đề cột trước khi "
                "lập báo cáo."
            )
        else:
            report_numeric_columns = get_numeric_columns(report_dataframe)
            report_columns_error = None

        title = st.text_input(
            "Tiêu đề nghiên cứu",
            value="Báo cáo phân tích dữ liệu khảo sát",
            key="report_title",
            on_change=reset_report_result,
        )
        report_analysis_columns = st.multiselect(
            "Biến số đưa vào thống kê mô tả và tương quan",
            options=report_numeric_columns,
            default=get_default_analysis_columns(
                report_source_key,
                report_sheet_name,
                report_numeric_columns,
            ),
            key=f"report_analysis_columns_{report_source_key}_{report_sheet_name}",
            on_change=reset_report_result,
            help=(
                "Chọn câu hỏi hoặc biến nghiên cứu; bỏ mã định danh, tuổi hay "
                "cột số không cần phân tích."
            ),
        )
        alpha_columns = st.multiselect(
            "Câu hỏi dạng số để tính Cronbach’s Alpha (không bắt buộc)",
            options=report_numeric_columns,
            key=f"report_alpha_columns_{report_source_key}_{report_sheet_name}",
            on_change=reset_report_result,
            help="Chỉ chọn các câu hỏi thuộc cùng một thang đo.",
        )
        default_reverse_items = get_default_reverse_items(
            report_source_key,
            report_sheet_name,
            alpha_columns,
        )
        reverse_items = st.multiselect(
            "Câu nghịch cần đảo điểm trong thang đo (không bắt buộc)",
            options=alpha_columns,
            default=default_reverse_items,
            key=f"report_reverse_items_{report_source_key}_{report_sheet_name}",
            on_change=reset_report_result,
            help=(
                "Các cặp câu nghịch đã chọn ở tab làm sạch được gợi ý tự động; "
                "hãy xác nhận câu và thang điểm trước khi tính."
            ),
        )
        scale_min = None
        scale_max = None
        if reverse_items:
            scale_columns = st.columns(2)
            scale_min = scale_columns[0].number_input(
                "Cận dưới thang điểm",
                value=1.0,
                key=f"report_scale_min_{report_source_key}_{report_sheet_name}",
                on_change=reset_report_result,
            )
            scale_max = scale_columns[1].number_input(
                "Cận trên thang điểm",
                value=5.0,
                key=f"report_scale_max_{report_source_key}_{report_sheet_name}",
                on_change=reset_report_result,
            )
        distribution_options = ["(Không chọn)"] + report_numeric_columns
        report_distribution = st.selectbox(
            "Biến số minh họa trong báo cáo",
            options=distribution_options,
            index=1 if report_numeric_columns else 0,
            key="report_distribution",
            on_change=reset_report_result,
        )
        demographic_options = ["(Không chọn)"] + list(report_dataframe.columns)
        report_demographic = st.selectbox(
            "Biến phân loại minh họa trong báo cáo",
            options=demographic_options,
            index=1 if len(demographic_options) > 1 else 0,
            key="report_demographic",
            on_change=reset_report_result,
        )

        if report_columns_error:
            st.error(report_columns_error)
        elif report_dataframe.empty or len(report_dataframe.columns) == 0:
            st.warning("Trang tính chưa có dữ liệu để lập báo cáo.")
        elif st.button(
            "Tạo báo cáo nghiên cứu",
            type="primary",
            use_container_width=True,
            key="create_research_report",
        ):
            if alpha_columns and len(alpha_columns) < 2:
                st.error(
                    "Hãy chọn ít nhất hai câu hỏi dạng số để tính "
                    "Cronbach’s Alpha."
                )
            elif not title.strip():
                st.error("Hãy nhập tiêu đề nghiên cứu.")
            else:
                alpha_result = None
                alpha_valid = True
                if alpha_columns:
                    try:
                        alpha_result = cronbach_alpha(
                            report_dataframe,
                            alpha_columns,
                            reverse_items=reverse_items,
                            scale_min=scale_min,
                            scale_max=scale_max,
                        )
                    except ValueError as error:
                        st.error(f"Không tính được Cronbach’s Alpha: {error}")
                        alpha_valid = False
                    else:
                        if alpha_result["alpha"] < 0:
                            st.warning(
                                "Cronbach’s Alpha âm. Kiểm tra câu nghịch, "
                                "mã hóa ngược và thang điểm đã khai báo."
                            )

                if alpha_valid:
                    report_figures = {}
                    if report_distribution != "(Không chọn)":
                        try:
                            report_figures["Phân phối và boxplot"] = (
                                create_distribution_figure(
                                    report_dataframe, report_distribution
                                )
                            )
                        except ValueError as error:
                            st.warning(
                                f"Không tạo được biểu đồ phân phối: {error}"
                            )
                    if len(report_analysis_columns) >= 2:
                        try:
                            report_figures["Tương quan Pearson"] = (
                                create_correlation_figure(
                                    report_dataframe,
                                    "pearson",
                                    columns=report_analysis_columns,
                                )
                            )
                        except ValueError as error:
                            st.info(
                                f"Không tạo được heatmap tương quan: {error}"
                            )
                    if report_demographic != "(Không chọn)":
                        try:
                            report_figures["Biểu đồ nhân khẩu học"] = (
                                create_demographic_figure(
                                    report_dataframe, report_demographic, "bar"
                                )
                            )
                        except ValueError as error:
                            st.warning(
                                "Không tạo được biểu đồ nhân khẩu học: "
                                f"{error}"
                            )

                    report_metadata = get_report_metadata(
                        report_source_key,
                        report_source_label,
                        report_sheet_name,
                    )
                    try:
                        word_data, excel_data = build_research_reports(
                            title,
                            report_dataframe,
                            metadata=report_metadata,
                            alpha_result=alpha_result,
                            figures=report_figures,
                            columns=report_analysis_columns,
                        )
                        report_statistics = descriptive_statistics(
                            report_dataframe,
                            columns=report_analysis_columns,
                        )
                        report_correlations = {}
                        for method in ("pearson", "spearman"):
                            try:
                                report_correlations[method] = correlation_matrix(
                                    report_dataframe,
                                    method,
                                    columns=report_analysis_columns,
                                )
                            except ValueError:
                                report_correlations[method] = None
                    except (OSError, TypeError, ValueError) as error:
                        st.error(f"Không tạo được báo cáo: {error}")
                    else:
                        st.session_state.report_files = {
                            "word": word_data,
                            "excel": excel_data,
                            "statistics": report_statistics,
                            "correlations": report_correlations,
                            "alpha": alpha_result,
                        }
                        st.success("Đã tạo xong báo cáo nghiên cứu.")
                    finally:
                        for report_figure in report_figures.values():
                            plt.close(report_figure)

        if st.session_state.report_files is not None:
            report_files = st.session_state.report_files
            st.caption(
                f"Nguồn: {report_source_label} · "
                f"Trang tính: {report_sheet_name} · "
                f"{len(report_dataframe):,} dòng"
            )
            report_download_columns = st.columns(2)
            report_download_columns[0].download_button(
                "Tải báo cáo Word (.docx)",
                data=report_files["word"],
                file_name="bao_cao_nghien_cuu.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                type="primary",
                use_container_width=True,
                key="research_report_word_download",
            )
            report_download_columns[1].download_button(
                "Tải báo cáo Excel nhiều sheet (.xlsx)",
                data=report_files["excel"],
                file_name="bao_cao_nghien_cuu.xlsx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                use_container_width=True,
                key="research_report_excel_download",
            )
            st.markdown("#### Thống kê mô tả")
            if report_files["statistics"].empty:
                st.info("Không có biến định lượng để lập bảng thống kê.")
            else:
                st.dataframe(
                    report_files["statistics"],
                    use_container_width=True,
                    hide_index=True,
                )
            for method, matrix in report_files["correlations"].items():
                st.markdown(f"#### Tương quan {method.capitalize()}")
                if matrix is None:
                    st.info(
                        "Không đủ biến định lượng hợp lệ để tính ma trận này."
                    )
                else:
                    st.dataframe(matrix, use_container_width=True)
            if report_files["alpha"] is not None:
                st.metric(
                    "Cronbach’s Alpha",
                    f"{report_files['alpha']['alpha']:.3f}",
                    help=(
                        "Chỉ số tham khảo về độ nhất quán nội tại của các câu "
                        "hỏi đã chọn."
                    ),
                )

