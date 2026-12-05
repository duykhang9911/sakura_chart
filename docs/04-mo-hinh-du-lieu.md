Đọc file này để biết: các thực thể logic và biến giữ dữ liệu trong phiên.

# Mô hình dữ liệu trong bộ nhớ

Ứng dụng không dùng cơ sở dữ liệu; dữ liệu tồn tại trong phiên Streamlit.

| Thực thể | Nội dung | Ánh xạ trong ứng dụng |
|---|---|---|
| DATASET | Tên file và danh sách trang tính theo thứ tự | `file_name`, `sheet_names`, `df_raw` |
| COLUMN_PROFILE | Trang tính, tên cột, kiểu dữ liệu, số và tỷ lệ ô trống | Bảng `get_missing_summary(df_raw[sheet_name])` của từng trang |
| CLEANING_CONFIG | Trang/cột câu hỏi, cặp thuận/nghịch, quy tắc sàng lọc, cách điền chung, cột điền theo trang, cột IQR theo trang và hệ số `k` chung | Widget trong phiên; cấu hình áp dụng được lưu theo trang trong `last_result` |
| CLEANING_RESULT | Số dòng trước/sau, số phiếu bị lọc, dòng thiếu bị xóa, số lượt bị đánh dấu theo quy tắc, ô đã điền, dòng ngoại lai và vị trí dòng gốc bị loại | `last_result` có tổng, cấu hình và chi tiết theo trang; dữ liệu sạch ở `df_clean` |
| MERGE_SOURCE | Tên file, trang tính, bảng dữ liệu và cột mã đã chọn | Các bản sao trong lúc ghép, chỉ tồn tại trong phiên |
| DUPLICATE_SELECTION | ID trùng, các dòng ứng viên và dòng người dùng chọn giữ lại | `find_duplicate_records()` và các lựa chọn trên giao diện |
| MERGE_RESULT | Số dòng ban đầu, ID trùng bị loại, số dòng sau ghép, trường mâu thuẫn, bảng kết quả và vị trí nguồn không xuất hiện trong kết quả | `st.session_state.merge_result` |
| AUDIT_EXPORT | Bản sao dữ liệu gốc cùng vị trí dòng bị loại để tô đỏ khi xuất Excel | `merge_audit_sheets`, `merge_audit_rows` hoặc `last_result.removed_positions` |
| REPORT_CONFIG | Nguồn/trang, biến dùng cho thống kê/tương quan, câu hỏi Alpha, câu nghịch và cận thang điểm | Widget báo cáo trong phiên Streamlit |
| REPORT_RESULT | Word/Excel, bảng thống kê, ma trận tương quan và kết quả Alpha | `report_files`; tạo trong bộ nhớ để tải xuống |

`df_raw` giữ nguyên dữ liệu của mọi trang tính và giữ thứ tự như trong workbook.
Mỗi lần bấm làm sạch, ứng dụng tạo kết quả mới từ bản gốc. Trang được chọn qua
sàng lọc, điền ô trống rồi lọc IQR; trang không chọn được sao chép nguyên trạng
vào `df_clean`. Tải file mới sẽ xóa kết quả và lựa chọn cũ trước khi nhận
workbook mới.

Thống kê/tương quan lưu lựa chọn biến trong widget báo cáo; mã hóa ngược Alpha
lưu câu nghịch và cận thang điểm. Báo cáo dùng các lựa chọn đó để ghi rõ phương
pháp và các giới hạn cần người nghiên cứu xác nhận.

Ghép dữ liệu đọc các trang đã chọn vào bộ nhớ, không sửa nguồn. ID trùng có thể
được xử lý bằng cách giữ dòng đầu/cuối hoặc cho người dùng xem các dòng ứng
viên rồi chọn một dòng giữ lại. Kết quả ghép tạm chỉ được giữ trong phiên.
