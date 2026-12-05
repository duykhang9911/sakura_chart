Đọc file này để biết cách chạy ứng dụng, các ca kiểm thử hồi quy và checklist bàn giao.

# Chạy ứng dụng

Trên Windows, bấm đúp `scripts\chay_ung_dung.bat`; hoặc mở terminal tại thư mục gốc của ứng dụng:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
streamlit run app.py
```

Sau đó mở `http://localhost:8501`.

# Kịch bản kiểm thử hồi quy

| # | Thao tác | Kết quả cần thấy |
|---|---|---|
| 1 | Workbook nhiều trang; chọn một trang để làm sạch, trang khác không chọn | Trang được chọn được làm sạch; trang không chọn giữ nguyên; file tải về giữ tên và thứ tự |
| 2 | File không có ô trống; bật lọc giá trị bất thường | Thông báo không có ô trống; lọc vẫn chạy |
| 3 | Có cột trống hoàn toàn | Nêu tên cột; không hiện lỗi khó hiểu |
| 4 | Không có cột số; chọn Mean hoặc Median | Thông báo không có cột số để điền |
| 5 | Tải file `.xls` hợp lệ có nhiều trang | Đọc và xử lý được mọi trang; đã kiểm tra chọn bộ đọc xlrd, cần file mẫu `.xls` để thử trọn vẹn |
| 6 | File rỗng, sai phần mở rộng hoặc hỏng | Thông báo cách khắc phục; ứng dụng tiếp tục hoạt động |
| 7 | Chạy IQR với `k = 0.5`, sau đó `k = 3` trên cùng dữ liệu | Số dòng bị loại thay đổi theo độ rộng ngưỡng |
| 8 | Đang có kết quả, tải một file khác | Kết quả cũ bị xóa; file mới được tổng quan |
| 9 | Chọn câu hỏi có đáp án như `2, 2, trống, 2`; bật đáp án đồng loạt | Phiếu bị đánh dấu; ô trống bị bỏ qua |
| 10 | Chọn 9 câu trả lời `1,2,3` lặp đủ 3 chu kỳ; thử chuỗi không lặp | Chuỗi lặp bị đánh dấu đúng; chuỗi khác không bị loại |
| 11 | Chọn cặp thuận/nghịch; thử `1/1`, `4/4`, `5/5`, `3/3` | Chỉ hai trường hợp điểm 4/5 bị đánh dấu |
| 12 | Bật đồng thời nhiều quy tắc và tạo phiếu khớp nhiều điều kiện | Dòng chỉ bị loại một lần; số liệu theo nguyên nhân được hiển thị và có thể chồng lặp |
| 13 | Chọn cột câu hỏi IQR riêng, đồng thời có ID/tuổi số | Chỉ các cột IQR được chọn ảnh hưởng dòng bị loại |
| 14 | Năm câu Likert, mỗi câu có 80% điểm 5 và IQR bằng 0 | Cảnh báo IQR bằng 0 và xem trước 132/200 dòng bị loại trước khi áp dụng |
| 15 | Chọn Mode với cột số và cột chữ bị thiếu | Mặc định chỉ chọn cột số; cột chữ chỉ được điền khi người dùng chọn |
| 16 | Điền Mean/Median vào cột dạng số nguyên có giá trị thiếu | Cảnh báo nếu giá trị điền có thể là số thập phân |
| 17 | Tính Alpha cho 3 câu thuận, thêm câu nghịch chưa đảo rồi đảo với thang 1–5 | Alpha lần lượt xấp xỉ 0.916, -0.059 và 0.939 |
| 18 | Chọn biến thống kê/tương quan có kèm ID và tuổi | Bảng/heatmap chỉ dùng biến đã chọn |
| 19 | Tạo Word/Excel từ dữ liệu đã làm sạch hoặc ghép | Có phần phương pháp và cảnh báo nội dung tự động cần rà soát |

## Kết quả kiểm tra hiện tại

- Đạt: `python -m unittest discover -s tests -v` chạy 22 kiểm thử; gồm unit test
  thuần cho `sakura_chart/cleaning.py`, AppTest cho lựa chọn cột, preview IQR,
  cảnh báo IQR bằng 0/Mean thập phân, đảo điểm Alpha, chọn biến và xuất báo cáo.
- Đạt: đọc workbook `.xlsx` nhiều trang, giữ đúng thứ tự và trang rỗng; điền Mean
  độc lập theo từng trang được chọn; giữ nguyên trang không chọn; kiểm tra giao diện IQR
  riêng từng trang; giữ nguyên dữ liệu gốc; xử lý bốn lựa chọn; kiểm tra hệ số
  IQR 0.5 và 3; xử lý file rỗng, sai định dạng và hỏng; xóa dữ liệu phiên cũ;
  ứng dụng khởi động và có đủ bốn tab.
- Đạt: kiểm tra đáp án đồng loạt có ô trống, chuỗi lặp đủ ba chu kỳ, cặp thuận/nghịch
  cùng điểm cao, dòng khớp nhiều quy tắc chỉ bị xóa một lần; AppTest xác nhận chọn
  trang, giữ nguyên trang không chọn, xuất đúng thứ tự và xóa kết quả cũ khi đổi lựa chọn.
- Chưa xác minh đọc một workbook `.xls` thật. Không có file mẫu, `xlwt` hoặc
  Excel/LibreOffice trong môi trường để tạo file thử; kiểm tra bộ đọc `xlrd`
  bằng giả lập không thay thế được phép thử trên file thật.

# Checklist hoàn thành

- [x] Đủ bảy tài liệu từ `01-boi-canh.md` đến `07-chay-va-kiem-thu.md`.
- [x] `scripts/` chỉ chứa script Windows `.bat`; mã làm sạch thuần nằm trong
  `sakura_chart/cleaning.py`; hướng dẫn ở `docs/guides/`.
- [x] `app.py` chạy bằng `streamlit run app.py`.
- [x] Thư viện sử dụng được khai báo/pin trong `requirements.txt` và nằm trong stack đã được duyệt.
- [x] `df_raw` không bị ghi đè; file mới xóa kết quả cũ.
- [x] Đọc và xuất tất cả trang tính; chỉ làm sạch trang được chọn, giữ nguyên trang khác.
- [x] Sàng lọc ba kiểu trả lời đã thống nhất; chọn trang/cột xử lý, IQR và biến
  thống kê/tương quan.
- [x] Có cảnh báo/preview IQR, cảnh báo điền thập phân, đảo điểm Cronbach và
  phương pháp xử lý trong báo cáo.
- [x] Giao diện và thông báo đều bằng tiếng Việt dễ hiểu.
- [x] Biểu đồ tải được PNG/SVG; báo cáo có Word và Excel nhiều sheet kèm số liệu, nhận xét và hình minh họa.
- [x] 22 kiểm thử tự động đạt; [ ] chưa chạy được ca đọc workbook `.xls` thật.

## Kiểm thử ghép dữ liệu

Chạy các kiểm thử tự động từ thư mục gốc:

```powershell
python -m unittest discover -s tests -v
```

Các kiểm thử xác nhận kiểu ghép, loại ID trùng, chọn thủ công bản ghi giữ lại,
xử lý mâu thuẫn và không sửa bảng nguồn.

## Kiểm thử biểu đồ và báo cáo

- `tests/test_cleaning.py` kiểm tra hàm làm sạch thuần, lựa chọn cột, IQR bằng 0
  và khả năng tái hiện 132/200 dòng bị loại.
- `tests/test_research_reporting.py` kiểm tra thống kê/tương quan có chọn cột,
  ba kết quả Alpha, ảnh PNG/SVG và nội dung Word/Excel.
- `tests/test_app_cleaning.py` và `tests/test_app_research.py` kiểm tra các luồng
  AppTest gồm chọn cột, preview, cảnh báo, đảo điểm và tải báo cáo.
