# Sakura Chart

A Windows-only Streamlit application for merging and cleaning survey workbooks.
It reads every worksheet in `.xlsx` and `.xls`
files, applies the selected cleaning options independently to each worksheet,
and exports one `.xlsx` workbook with worksheet names and order preserved.
Researchers can select which worksheets to clean; unselected sheets stay
unchanged. Optional response-screening rules operate only on question columns
and positive/reverse question pairs selected by the user.

## Requirements

- Python 3.10 or later

## Run on Windows

Double-click `scripts\chay_ung_dung.bat`, or use PowerShell in the project folder:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
streamlit run app.py
```

Open `http://localhost:8501`. The interface is in Vietnamese. See
[HUONG_DAN.html](./docs/guides/HUONG_DAN.html) for the user guide and
[HƯỚNG_DẪN_SỬ_DỤNG.md](./docs/guides/HƯỚNG_DẪN_SỬ_DỤNG.md) for detailed instructions.

## Application tabs

1. **Tải lên & tổng quan** — preview worksheets and missing values; optionally
   merge multiple Excel files, manually review duplicate IDs, resolve conflicting
   values, view merge statistics, download the merged workbook, or download a
   source workbook with rows omitted from the result highlighted in red.
2. **Làm sạch dữ liệu** — choose columns for missing-value handling and optional
   IQR filtering; Mode defaults to numeric columns, and IQR defaults to selected
   numeric survey questions. Preview IQR removals and zero-IQR warnings before
   applying. Calculations run independently per worksheet.

The cleaning tab optionally screens full straight-lining, repeated response
patterns, and high matching answers in user-defined positive/reverse item pairs.
Screening runs before missing-value filling and IQR filtering.
3. **Trực quan hóa biểu đồ** — create distribution, correlation, and demographic
   plots from selected original, cleaned, or merged data. Select the variables
   used in correlation heatmaps and download PNG/SVG.
4. **Xuất báo cáo nghiên cứu** — create a Vietnamese Word report or multi-sheet
   Excel workbook with selected descriptive/correlation variables, optional
   Cronbach's Alpha and reverse scoring, processing methods, comments, and charts.

Original worksheet data stays unchanged in Streamlit session memory. Merging and
cleaning operate on copies. No database or external data service is used.

## Project layout

- `app.py` — Streamlit entry point.
- `sakura_chart/` — data-processing package, including pure cleaning helpers.
- `scripts/` — Windows `.bat` setup/launch scripts.
- `docs/` — project documentation and user guides under `docs/guides/`.
- `tests/` — unit tests.
