Đọc file này để biết: công nghệ cố định, cách tách giao diện và xử lý dữ liệu.

# Công nghệ và kiến trúc

| Phần | Công nghệ |
|---|---|
| Ngôn ngữ | Python 3.10 trở lên |
| Giao diện | Streamlit, bốn tab |
| Xử lý dữ liệu | pandas, numpy |
| Excel | openpyxl cho `.xlsx`, xlrd cho `.xls` |
| Bảng tương tác của Streamlit | pyarrow |
| Biểu đồ | Matplotlib, Seaborn |
| Báo cáo Word | python-docx |
| Lưu tạm | `st.session_state`, trong bộ nhớ |

Không dùng thư viện khác ngoài danh sách công nghệ đã định.

## Nguyên tắc

- `app.py` ở thư mục gốc là điểm chạy Streamlit; các phép xử lý ghép/làm sạch
  thuần nằm trong package `sakura_chart/`.
- `sakura_chart/cleaning.py` chứa điền khuyết, lọc IQR, phát hiện chuỗi lặp và
  sàng lọc phản hồi; các hàm không phụ thuộc Streamlit.
- `sakura_chart/excel_export.py` xuất workbook trong bộ nhớ và tô màu các dòng
  theo vị trí gốc do luồng làm sạch/ghép ghi nhận.
- `sakura_chart/research_reporting.py` tính thống kê mô tả, ma trận tương quan,
  Cronbach’s Alpha, vẽ biểu đồ và tạo báo cáo Word/Excel trong bộ nhớ.
- Script cài đặt/chạy Windows `.bat` được gom trong `scripts/`; hướng dẫn người dùng nằm trong
  `docs/guides/`; kiểm thử nằm trong `tests/`.
- Các hàm xử lý nhận dữ liệu và trả dữ liệu, không gọi `st.*`.
- `df_raw` là ánh xạ từ tên trang tính sang dữ liệu gốc; luôn sao chép từng trang
  trước khi làm sạch, không ghi đè dữ liệu nguồn.
- Chọn trang tính cần làm sạch; trang không chọn được giữ nguyên khi xuất.
- Người dùng chọn cột câu hỏi và cặp câu thuận/nghịch riêng theo trang. Các quy
  tắc sàng lọc chạy trên bản gốc trước khi điền ô trống và IQR.
- Cách điền và hệ số IQR áp dụng chung cho các trang được chọn; cột điền và cột
  IQR được chọn riêng theo trang. Phép tính riêng trong từng trang. Giao diện
  mặc định chỉ chọn cột số cho Mode và chọn câu hỏi số đã khai báo cho IQR.
- Thống kê, tương quan và heatmap nhận danh sách cột số được chọn; Alpha nhận
  danh sách câu nghịch cùng cận thang điểm tùy chọn.
- Tải file mới thì xóa kết quả làm sạch của file cũ ở tất cả các trang.
- Ghi Excel vào `BytesIO`, đưa bytes cho nút tải xuống; không ghi ra đĩa.
- File đối chiếu xuất từ bản dữ liệu gốc; các dòng không có trong kết quả được
  tô đỏ, còn file kết quả sạch được tải riêng.
- Biểu đồ và báo cáo chỉ đọc bản dữ liệu được người dùng chọn; báo cáo có thể
  dùng dữ liệu gốc, đã làm sạch hoặc đã ghép, không sửa các kết quả trong phiên.

## Khóa phiên làm việc

- `df_raw`: ánh xạ tên trang tính và dữ liệu gốc của mọi trang.
- `file_name`, `sheet_names`: tên file và danh sách tên trang theo thứ tự.
- `df_clean`: ánh xạ tên trang tính và kết quả làm sạch tương ứng.
- `upload_version`: đổi khóa giao diện khi tải workbook mới để không giữ nhầm
  lựa chọn cột/trang của file trước.
- `last_result`: tổng số dòng trước/sau, số phiếu bị loại theo nguyên nhân, số ô
  đã điền, số dòng ngoại lai đã loại và cấu hình xử lý theo từng trang.
