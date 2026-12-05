# AGENT.md: Quy tắc dành cho AI Agent

Dự án: Ứng dụng ghép và làm sạch dữ liệu khảo sát Excel · Phiên bản 1.4

## 1. Bối cảnh dự án (Context)

Mục tiêu: ứng dụng web chạy trên localhost bằng Python và Streamlit, giúp nhà nghiên cứu ghép, đối chiếu và làm sạch file Excel dữ liệu khảo sát. Agent phải đọc mục này trước khi làm bất cứ việc gì.

Người dùng (actor):

- Actor chính: Nhà nghiên cứu (giáo viên văn, không có kiến thức công nghệ), dùng máy Windows và thao tác hoàn toàn qua trình duyệt. Giao diện, nhãn nút và thông báo lỗi phải bằng tiếng Việt, đơn giản, không dùng thuật ngữ kỹ thuật.
- Actor phụ: Hệ thống xử lý (pandas, openpyxl), tự động đọc file, ghép dữ liệu, đối chiếu thông tin mâu thuẫn, thống kê, sàng lọc phiếu theo quy tắc người dùng chọn, điền khuyết, lọc ngoại lai và xuất file.

Kiến trúc tổng thể:

- Trình duyệt (`localhost:8501`) giao tiếp với điểm chạy Streamlit `app.py` ở thư mục gốc; mã xử lý dữ liệu nằm trong package `sakura_chart/`.
- Bốn tab dùng lớp xử lý dữ liệu (pandas, numpy).
- Dữ liệu tạm nằm trong `st.session_state`. Không có cơ sở dữ liệu.
- File Excel đi vào qua `st.file_uploader` và đi ra qua `st.download_button`.

Mô hình dữ liệu logic (chỉ tồn tại trong bộ nhớ):

| Thực thể | Thuộc tính chính | Quan hệ |
|---|---|---|
| DATASET | file_name, sheet_names | Có nhiều COLUMN_PROFILE và một CLEANING_CONFIG |
| COLUMN_PROFILE | sheet_name, column_name, dtype, missing_count, missing_pct | Thuộc về một trang tính của DATASET |
| CLEANING_CONFIG | selected_sheets, question_columns, reverse_pairs, ba công tắc sàng lọc, fill_method, remove_outliers, iqr_factor | Cấu hình sàng lọc và làm sạch các trang được chọn |
| CLEANING_RESULT | Số dòng trước/sau, số phiếu bị loại theo nguyên nhân, số ô đã điền, số dòng ngoại lai đã loại | Có kết quả tổng và kết quả riêng từng trang tính |
| MERGE_RESULT | Số dòng theo nguồn, mã trùng bị loại, số dòng sau ghép, trường mâu thuẫn, bảng kết quả | Kết quả ghép nhiều file trong phiên hiện tại |

Luồng sử dụng: tải file lên, xem tổng quan tất cả trang tính; nếu cần, ghép nhiều file và đối chiếu thông tin mâu thuẫn trong tab này; sau đó chọn trang cần làm sạch, chọn cột câu hỏi và các quy tắc sàng lọc, chọn cách điền khuyết và lọc IQR, rồi tải workbook về. Các thao tác làm sạch chỉ áp dụng cho trang được chọn; mỗi trang được xử lý độc lập. Trang không chọn vẫn được giữ nguyên trong file xuất.

## 2. Mục đích của tài liệu

Tài liệu này giới hạn phạm vi hành động của AI Agent trong dự án. Agent chỉ được làm những việc nêu ở mục 3, chỉ dùng công nghệ nêu ở mục 5, và phải hỏi lại người dùng trước khi làm bất cứ điều gì nằm ngoài hai mục đó. Khi quy tắc trong tài liệu này mâu thuẫn với suy đoán của Agent về điều «tốt hơn», quy tắc trong tài liệu luôn được ưu tiên.

## 3. Phạm vi nghiệp vụ được phép

Agent chỉ được xây dựng và sửa các chức năng sau:

| # | Chức năng | Giới hạn cho phép |
|---|---|---|
| 1 | Tải lên file | Chỉ `.xlsx` và `.xls`, qua `st.file_uploader`; đọc tất cả trang tính; có thể chọn nhiều file cho chức năng ghép |
| 2 | Tổng quan dữ liệu | Với từng trang tính: xem nhanh bảng (`head`), kích thước, kiểu dữ liệu, giá trị khuyết thiếu theo cột |
| 3 | Chọn trang tính | Chọn toàn bộ hoặc một số trang cần làm sạch; trang không chọn được giữ nguyên |
| 4 | Sàng lọc phiếu trả lời | Chọn cột câu hỏi riêng từng trang; tùy chọn loại đáp án đồng loạt, chuỗi lặp hoặc mâu thuẫn cặp câu thuận/nghịch |
| 5 | Điền khuyết thiếu | Chỉ 4 lựa chọn: Mean, Median, Mode, Xóa dòng; chọn cột riêng từng trang; giao diện mặc định chọn cột số, riêng Xóa dòng mặc định chọn mọi cột; cảnh báo khi Mean/Median có thể tạo điểm thập phân trên thang nguyên |
| 6 | Lọc ngoại lai | Chỉ phương pháp khoảng tứ phân vị (IQR); chọn cột số riêng từng trang, mặc định là câu hỏi dạng số đã chọn; hệ số k mặc định 1.5; xem trước số dòng bị loại và cảnh báo khi IQR bằng 0 |
| 7 | Tải xuống | Xuất một file `.xlsx` giữ tất cả trang theo tên/thứ tự; làm sạch trang được chọn và giữ nguyên trang không chọn |
| 8 | Ghép và đối chiếu nhiều file | Chọn từ hai file Excel trở lên và trang tính cần ghép; chọn cột mã riêng cho từng nguồn; xem từng nhóm ID trùng và chọn dòng giữ lại hoặc chọn giữ đầu/cuối; ghép Inner/Left/Outer; hiển thị mâu thuẫn và loại dòng mâu thuẫn hoặc ưu tiên nguồn chính; tải kết quả `.xlsx`. |
| 9 | Trực quan hóa dữ liệu | Chọn biến định lượng để vẽ histogram có KDE, boxplot, heatmap Pearson/Spearman trên các cột người dùng chọn, biểu đồ cột hoặc tròn; tải ảnh PNG/SVG. |
| 10 | Báo cáo nghiên cứu | Chọn biến cho thống kê/tương quan; tính Cronbach’s Alpha tùy chọn và có thể đảo điểm câu nghịch theo thang điểm khai báo; kèm tóm tắt làm sạch/ghép, nhận xét cơ bản, phương pháp xử lý và biểu đồ; tải báo cáo `.docx` hoặc Excel nhiều sheet. |

Giao diện bố trí bằng `st.tabs` gồm 4 tab: «Tải lên & tổng quan»,
«Làm sạch dữ liệu», «Trực quan hóa biểu đồ» và «Xuất báo cáo nghiên cứu».

Trong tab làm sạch, mặc định chọn toàn bộ trang tính; người dùng có thể chỉ chọn một số trang. Cùng phương pháp điền và hệ số IQR áp dụng cho các trang được chọn. Trung bình/trung vị, giá trị thường gặp và ngưỡng IQR được tính riêng trong từng trang, không gộp dữ liệu giữa các trang. Trang không chọn và trang rỗng vẫn được giữ trong file tải xuống.

## 4. Ngoài phạm vi (nghiêm cấm tự ý thêm)

Agent không được tự thêm các mục dưới đây, kể cả khi thấy «hữu ích» hoặc «chỉ tốn vài dòng code». Sàng lọc thiên lệch chỉ được giới hạn ở ba quy tắc nêu tại mục 3:

- Phương pháp điền khuyết hoặc lọc ngoại lai khác (KNN, hồi quy, Z-score, Isolation Forest, Winsorize, v.v.).
- Phân tích thống kê hoặc học máy ngoài thống kê mô tả, tương quan Pearson/Spearman và Cronbach’s Alpha đã nêu (t-test, ANOVA, hồi quy, EFA, phân cụm, v.v.).
- Đăng nhập, phân quyền, nhiều người dùng, lưu lịch sử làm việc.
- Cơ sở dữ liệu (SQLite, PostgreSQL, v.v.) hoặc lưu file lên máy chủ.
- Gọi API bên ngoài, dịch vụ đám mây, mô hình AI/LLM, kết nối internet.
- Định dạng file khác ngoài `.xlsx` / `.xls` (CSV, Google Sheets, SPSS, v.v.).
- Tự ý sửa dữ liệu ngoài lựa chọn của người dùng (đổi tên cột, ép kiểu, xóa cột, chuẩn hóa văn bản).
- Đóng gói hoặc triển khai ngoài hai tệp hỗ trợ nêu ở mục 6 (Docker, `.exe`, deploy lên cloud, bản cho Mac hoặc Linux).
- Đa ngôn ngữ, giao diện sáng/tối tùy biến.

## 5. Công nghệ cố định

| Thành phần | Công nghệ bắt buộc | Không được thay bằng |
|---|---|---|
| Ngôn ngữ | Python 3.10+ | Ngôn ngữ khác |
| Giao diện web | Streamlit | Flask, Django, FastAPI, Gradio, Dash |
| Xử lý dữ liệu | pandas, numpy | Polars, Dask, Spark |
| Đọc/ghi Excel | openpyxl (`.xlsx`), xlrd (`.xls`) | xlsxwriter, pyxlsb, v.v. |
| Biểu đồ và báo cáo | Matplotlib, Seaborn, python-docx | Thư viện vẽ/báo cáo khác |
| Lưu trữ tạm | `st.session_state` (trong bộ nhớ) | Cơ sở dữ liệu, file tạm trên đĩa |
| Chạy ứng dụng | `streamlit run app.py` từ thư mục gốc trên localhost | Máy chủ web khác |

Quy tắc đi kèm:

- Không thêm thư viện mới ngoài bảng trên. Nếu thật sự cần, phải hỏi và được xác nhận trước.
- Không nâng hoặc hạ phiên bản major của thư viện đã chọn khi chưa được đồng ý.
- Nếu một yêu cầu không thể thực hiện bằng stack này, Agent phải báo rõ lý do, không được âm thầm đổi công nghệ.

## 6. Kiến trúc phải giữ nguyên

- Cấu trúc: `app.py` và `requirements.txt` ở thư mục gốc; `sakura_chart/` chứa xử lý dữ liệu; `scripts/` chỉ chứa script Windows `.bat`; `docs/` chứa tài liệu dự án và hướng dẫn người dùng; `tests/` chứa kiểm thử; `.streamlit/` chứa cấu hình giao diện.
- Script Windows chính là `scripts/chay_ung_dung.bat`; script chỉ tạo môi trường ảo, cài thư viện từ `requirements.txt` và chạy `streamlit run app.py` sau khi chuyển về thư mục gốc.
- Các hàm xử lý dữ liệu là hàm thuần: nhận file, bảng hoặc ánh xạ các trang tính; trả dữ liệu/bảng/file trong bộ nhớ, không gọi lệnh `st.*` bên trong.
- Logic làm sạch thuần nằm trong `sakura_chart/cleaning.py`; `app.py` chỉ dựng giao diện và gọi các hàm xử lý.
- Dữ liệu gốc của mọi trang tính giữ nguyên trong `st.session_state.df_raw` dạng ánh xạ tên trang tính sang DataFrame; mọi thao tác làm việc trên bản sao trong `df_clean` để luôn có thể làm lại từ đầu.
- Dữ liệu ghép được tạo từ bản sao các trang người dùng chọn; không ghi đè các bảng nguồn. Kết quả ghép tạm nằm trong `st.session_state.merge_result`.
- `sheet_names` giữ tên và thứ tự trang tính; `last_result` giữ số liệu tổng và số liệu riêng theo từng trang, gồm số phiếu bị loại theo từng nguyên nhân.
- Các phép tính biểu đồ, thống kê và xuất báo cáo thuần nằm trong
  `sakura_chart/research_reporting.py`; không gọi `st.*` và không ghi file ra đĩa.
- Biểu đồ và báo cáo có thể dùng dữ liệu đã làm sạch, dữ liệu ghép hoặc trang gốc
  người dùng chọn. Phân tích không ghi đè các bảng nguồn hoặc kết quả trong phiên.
- `upload_version` đổi khóa các lựa chọn trên giao diện khi tải workbook mới, tránh dùng nhầm cấu hình của file trước.
- Người dùng chọn trang tính trong tab làm sạch; danh sách rỗng không được làm sạch. Trang không chọn được sao chép nguyên trạng vào file xuất.
- Cột câu hỏi và các cặp câu thuận/nghịch được chọn riêng cho từng trang. Các cột chưa chọn không được dùng để sàng lọc thiên lệch.
- Không ghi file ra đĩa; xuất file bằng `BytesIO` rồi đưa vào `st.download_button`.
- File xuất giữ dữ liệu dạng bảng cùng tên/thứ tự trang tính; không cam kết giữ định dạng ô, biểu đồ hoặc công thức của workbook nguồn.
- Giữ bốn tab đã nêu ở mục 3 và tên gọi tương ứng.

## 7. Quy tắc nghiệp vụ

- Mean và Median chỉ áp dụng cho cột số. Mode áp dụng được cho mọi cột; giao diện mặc định chọn cột số, người dùng có thể chọn thêm cột chữ. Với cột chữ được chọn khi dùng Mean hoặc Median, bỏ qua cột đó và thông báo.
- Xóa dòng: dùng `dropna()` trên toàn bảng (hoặc trên các cột người dùng chọn, nếu giao diện có cho chọn).
- Mặc định chọn tất cả trang tính; người dùng có thể chọn một phần. Điền khuyết, sàng lọc và IQR chỉ chạy trên trang được chọn. Trang không chọn được giữ nguyên trong file tải xuống.
- Ba quy tắc sàng lọc mặc định tắt và được bật/tắt riêng: (1) chọn cùng một đáp án cho ít nhất hai câu đã trả lời; ô trống bị bỏ qua; (2) chuỗi câu trả lời đầy đủ là một chu kỳ dài từ 2 trở lên, lặp liên tiếp ít nhất 3 lần theo thứ tự cột trong bảng; (3) ít nhất một cặp câu thuận/nghịch do người dùng chọn có cùng điểm từ 4 trở lên trên thang 1–5. Không tự suy đoán cột câu hỏi hoặc cặp câu đảo chiều.
- Nếu một dòng khớp nhiều quy tắc, chỉ xóa dòng một lần; số liệu theo từng nguyên nhân có thể chồng lặp và phải được ghi chú rõ.
- IQR: trong từng trang được chọn, chỉ tính trên các cột số người dùng chọn; giao diện mặc định chọn câu hỏi dạng số đã chọn. Tính Q1, Q3 riêng cho từng cột; giữ giá trị trong khoảng [Q1 - k × IQR, Q3 + k × IQR]. Loại dòng nếu bất kỳ cột được chọn nào nằm ngoài ngưỡng. Hiển thị số dòng dự kiến bị loại và cảnh báo nếu IQR bằng 0; không tự thay đổi cách tính.
- Cronbach’s Alpha: chỉ tính trên các câu hỏi người dùng chọn. Câu nghịch chỉ được đảo điểm khi người dùng chọn câu đó và khai báo cận dưới/cận trên; công thức đảo là `min + max - điểm`. Cảnh báo khi Alpha âm; không tự suy đoán câu nghịch hoặc cận thang đo.
- Thống kê mô tả và tương quan chỉ dùng các cột số người dùng chọn; biểu đồ tương quan cũng dùng đúng các cột đã chọn.
- Ghép nhiều file chỉ trên các trang tính và cột mã định danh người dùng chọn. Từ chối cột mã có ô trống để tránh ghép nhầm các mã rỗng; với ID trùng, người dùng có thể tự chọn dòng giữ lại hoặc giữ dòng đầu/cuối.
- Cột khóa có thể mang tên khác nhau giữa các file. Giữ tên khóa của file đầu tiên trong kết quả; các cột dữ liệu trùng tên được gắn hậu tố nguồn.
- Chỉ tính mâu thuẫn khi từ hai nguồn có giá trị không trống khác nhau cho cùng mã và cùng trường; ô trống không được xem là mâu thuẫn. Nguồn chính do người dùng chọn; khi ưu tiên nguồn này, ô trống có thể lấy giá trị từ nguồn khác.
- Left Join giữ mã của file đầu tiên; Inner Join chỉ giữ mã có ở tất cả file; Outer Join giữ mã từ mọi file. Khi có từ ba file, áp dụng lựa chọn này tuần tự theo thứ tự tải lên.
- File ghép xuất thành một trang tính `.xlsx`; file nguồn không bị thay đổi.
- Thứ tự xử lý: sàng lọc thiên lệch trên dữ liệu gốc trước, điền khuyết thiếu sau, rồi lọc IQR.
- Hiển thị số dòng trước/sau, số phiếu bị loại duy nhất, số lượt bị đánh dấu theo từng quy tắc, số ô đã điền và số dòng ngoại lai đã loại; có tổng workbook và chi tiết từng trang.
- Xuất tất cả trang tính theo đúng thứ tự và tên ban đầu; trang không chọn được giữ nguyên, trang rỗng vẫn được giữ.
- Không tự ý thay đổi dữ liệu ngoài thao tác người dùng đã chọn.

## 8. Quy tắc viết code

- Chú thích bằng tiếng Việt; tên biến và tên hàm bằng tiếng Anh.
- Xử lý lỗi thân thiện bằng `st.error` / `st.warning` cho các trường hợp: file rỗng, sai định dạng, trang tính không có cột số, tất cả giá trị trong cột bị khuyết.
- Không hard-code đường dẫn tuyệt đối; không để lại lệnh `print` gỡ lỗi.
- Chỉ sửa đúng phần được yêu cầu; không refactor, đổi tên hay tái cấu trúc phần không liên quan.
- Không thêm tính năng «tiện thể».

## 9. Khi yêu cầu vượt phạm vi

Nếu người dùng hoặc chính Agent nhận ra một việc nằm ngoài mục 3 hoặc mục 5, Agent phải làm theo thứ tự:

1. Dừng lại, chưa viết code cho phần đó.
2. Nói rõ việc nào ngoài phạm vi và nó vi phạm mục nào của tài liệu này.
3. Đề xuất phương án (nếu có) và nêu ảnh hưởng đến nghiệp vụ hoặc công nghệ.
4. Chờ người dùng xác nhận rõ ràng. Chỉ sau khi được xác nhận mới thực hiện và cập nhật lại AGENT.md.

Không làm trước rồi báo sau.

## 10. Checklist trước khi trả kết quả

- [ ] Mọi chức năng đã làm đều có trong mục 3.
- [ ] Không dùng thư viện hay công nghệ ngoài mục 5.
- [ ] Không có tính năng thuộc mục 4.
- [ ] Hàm xử lý là hàm thuần; dữ liệu gốc của mọi trang tính không bị ghi đè.
- [ ] Đọc và xuất tất cả trang tính; chỉ làm sạch trang được chọn, giữ nguyên trang không chọn, tên và thứ tự.
- [ ] Chỉ dùng các cột câu hỏi/cặp thuận-nghịch người dùng đã chọn; từng quy tắc thiên lệch có thể bật/tắt riêng. Cột điền khuyết, lọc IQR, thống kê, tương quan và đảo điểm được người dùng chọn rõ ràng.
- [ ] Có xử lý lỗi cho các trường hợp ở mục 8.
- [ ] `requirements.txt` khớp với thư viện thực tế đang dùng.
- [ ] Biểu đồ có tải PNG/SVG; báo cáo Word và Excel nhiều sheet bao gồm thống kê, tương quan, nhận xét, tóm tắt xử lý dữ liệu và biểu đồ.
- [ ] Code chạy được bằng `streamlit run app.py`.
- [ ] Mọi chữ hiển thị cho người dùng đều bằng tiếng Việt và dễ hiểu với người không rành công nghệ.
- [ ] Tính năng ghép nhiều file giữ nguyên dữ liệu nguồn, báo số dòng bị loại do ID trùng, liệt kê mâu thuẫn và áp dụng đúng cách xử lý đã chọn.

## 11. Cách báo cáo kết quả

- Liệt kê file đã tạo hoặc sửa và các hàm chính đã thêm.
- Nêu rõ mọi giả định đã đặt ra.
- Nêu các điểm cần người dùng quyết định (nếu có), không tự quyết thay.
- Ngắn gọn, không mô tả lại toàn bộ code đã viết.

## 12. Giải thích chức năng bằng ngôn ngữ đơn giản

Phần này giúp người đọc không chuyên hiểu ứng dụng làm gì. Agent dùng cùng cách diễn đạt này cho nhãn và thông báo trên giao diện.

| Chức năng | Giải thích đơn giản |
|-----------|---------------------|
| Tải lên file Excel | Chọn file từ máy tính để ứng dụng đọc. Chỉ nhận `.xlsx` và `.xls`; ứng dụng đọc tất cả trang tính. |
| Xem tổng quan dữ liệu | Liếc nhanh từng trang tính: bao nhiêu dòng, bao nhiêu cột, mỗi cột là số hay chữ, mỗi cột đang trống bao nhiêu ô. |
| Chọn trang tính | Chọn trang cần làm sạch; trang không chọn vẫn nằm nguyên trong file tải xuống. |
| Sàng lọc đáp án đồng loạt | Bỏ phiếu có ít nhất hai câu đã trả lời nhưng tất cả câu đã trả lời đều cùng một đáp án. |
| Sàng lọc chuỗi lặp | Bỏ phiếu có chuỗi câu trả lời đầy đủ lặp một mẫu ít nhất ba lần liên tiếp. |
| Kiểm tra câu thuận/nghịch | Chọn cặp câu hỏi tương ứng; bỏ phiếu nếu hai câu có cùng điểm cao (4 hoặc 5 trên thang 1–5). |
| Điền Mean | Điền số trung bình của cột vào các ô trống (chỉ cột số). |
| Điền Median | Điền số nằm ở giữa khi xếp từ nhỏ đến lớn, ít bị ảnh hưởng bởi vài số quá lớn hoặc quá nhỏ (chỉ cột số). |
| Điền Mode | Điền giá trị xuất hiện nhiều nhất, dùng được cho cả cột chữ. |
| Xóa dòng | Bỏ những dòng có ô trống. |
| Lọc ngoại lai bằng IQR | Loại các giá trị bất thường (ví dụ tuổi 200). Ứng dụng tìm khoảng chứa phần lớn dữ liệu, mở rộng mỗi bên k lần (mặc định 1.5) rồi loại giá trị nằm ngoài. k càng nhỏ thì lọc càng gắt. |
| Tải file đã làm sạch | Bấm một nút để lưu kết quả thành file Excel mới. File gốc không bị thay đổi nên có thể làm lại. |
| Ghép nhiều file Excel | Ghép thông tin từ nhiều file theo mã người trả lời đã chọn; mã trùng trong từng file được xử lý theo lựa chọn đầu/cuối. |
| Chọn dòng đáng tin hơn | Xem các dòng có cùng mã và tự chọn một dòng giữ lại dựa trên nội dung hiển thị; ứng dụng không tự suy đoán độ tin cậy. |
| Đối chiếu thông tin | Xem các giá trị khác nhau giữa các file cho cùng mã; có thể bỏ dòng mâu thuẫn hoặc ưu tiên file chính thống. |
| Chọn kiểu ghép | Inner chỉ giữ mã có ở mọi file; Left giữ mọi mã trong file đầu; Outer giữ mọi mã từ tất cả file. |