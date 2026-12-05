# Sakura Chart - Hướng dẫn sử dụng trên Windows

Ứng dụng giúp thầy/cô xem và làm sạch tất cả trang tính trong file Excel.
Dữ liệu được xử lý trong phiên đang mở; file gốc không bị thay đổi.

## Mở ứng dụng

1. Cài Python 3.10 trở lên nếu máy chưa có.
2. Bấm đúp `scripts\chay_ung_dung.bat` trong thư mục dự án. Lần đầu ứng dụng chuẩn bị
   môi trường và thư viện, có thể mất vài phút.
3. Khi trình duyệt mở, vào `http://localhost:8501` nếu trang chưa tự hiện.

Cách mở bằng PowerShell tại thư mục ứng dụng:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
streamlit run app.py
```

## Tải file và xem tổng quan

Trong tab **Tải lên & tổng quan**, chọn file `.xlsx` hoặc `.xls`. Ứng dụng đọc
tất cả trang tính và hiển thị tên từng trang, số dòng, số cột, kiểu dữ liệu,
10 dòng đầu và số ô trống theo từng cột. Trang tính rỗng vẫn được giữ lại.

## Ghép và đối chiếu nhiều file

Trong phần **Ghép và đối chiếu nhiều file** của tab **Tải lên & tổng quan**,
chọn ít nhất hai file Excel. Với mỗi file, chọn trang tính cần ghép và cột mã
định danh tương ứng; các cột mã có thể mang tên khác nhau nhưng không được để
trống. Ứng dụng phát hiện mã lặp riêng trong từng file. Bạn có thể xem các dòng
có cùng mã rồi tự chọn dòng đáng tin hơn, hoặc tự động giữ dòng đầu tiên/cuối
cùng. Ứng dụng không tự suy đoán độ tin cậy của một dòng.

Chọn kiểu ghép phù hợp:

- **Inner:** chỉ giữ mã có trong tất cả file.
- **Left:** giữ toàn bộ mã của file đầu tiên.
- **Outer:** giữ mọi mã xuất hiện trong các file.

Khi cùng mã có một trường khác nhau giữa các file, bảng đối chiếu hiển thị mã,
tên trường, nguồn và giá trị tương ứng. Chọn bỏ các dòng có mâu thuẫn hoặc ưu
tiên một nguồn chính thống; nếu trường trong nguồn chính bị trống, ứng dụng lấy
giá trị có sẵn từ nguồn khác. Các cột dữ liệu trùng tên được gắn hậu tố nguồn.

Báo cáo hiển thị số dòng ban đầu, mã trùng đã loại, số dòng sau khi ghép và
số dòng trong kết quả cuối, cùng số dòng nguồn không được đưa vào kết quả.
Bấm **Tải file Excel đã ghép** để lưu kết quả thành một file `.xlsx`. Có thể
chọn thêm **Tải file nguồn đối chiếu (tô đỏ dòng bị loại)**; file này giữ nguyên
các dòng gốc và tô đỏ toàn bộ dòng không có trong kết quả ghép. Các file nguồn
không bị thay đổi.

## Chọn trang và sàng lọc phiếu

Trong tab **Làm sạch dữ liệu**, chọn một hoặc nhiều trang tính cần làm sạch.
Mặc định chọn tất cả. Trang không chọn sẽ được giữ nguyên trong file tải xuống.

Với từng trang, tích chọn các cột chứa câu hỏi khảo sát; không chọn mã phiếu,
tuổi hoặc cột thông tin khác. Có thể bật riêng từng quy tắc:

- **Đáp án đồng loạt:** bỏ phiếu nếu ít nhất hai câu đã trả lời đều có cùng đáp án.
  Câu để trống được bỏ qua.
- **Chuỗi lặp:** bỏ phiếu nếu toàn bộ câu đã chọn đều được trả lời và cả chuỗi
  lặp một mẫu ít nhất ba lần liên tiếp, theo thứ tự cột trong bảng.
- **Câu thuận/nghịch:** chọn từng cặp câu tương ứng. Với thang điểm 1–5, nếu
  hai câu trong ít nhất một cặp cùng được chấm 4 hoặc 5, phiếu bị đánh dấu.
  Điểm 1/1, 2/2 hoặc 3/3 không bị đánh dấu theo giới hạn quy tắc hiện tại.

Các quy tắc này chạy trên dữ liệu gốc trước khi điền ô trống và lọc IQR. Nếu
một phiếu khớp nhiều quy tắc, phiếu chỉ bị xóa một lần; số liệu từng nguyên nhân
có thể chồng lặp. Hãy xem lại phiếu bị đánh dấu trước khi dùng kết quả nghiên cứu.
Các quy tắc sàng lọc mặc định chưa bật; hãy tích chọn đúng quy tắc muốn sử dụng.

## Làm sạch dữ liệu

Trong tab **Làm sạch dữ liệu**, chọn một cách xử lý ô trống:

- **Mean:** điền số trung bình của cột; chỉ dùng cho cột số.
- **Median:** điền số ở giữa khi xếp từ nhỏ đến lớn; chỉ dùng cho cột số.
- **Mode:** điền giá trị xuất hiện nhiều nhất; mặc định chọn cột số, có thể
  chọn thêm cột chữ.
- **Xóa dòng:** bỏ các dòng có ít nhất một ô trống.

Cùng lựa chọn áp dụng cho các trang đã chọn, nhưng các con số dùng để điền được
tính riêng trong từng trang. Cột chữ bị bỏ qua khi chọn Mean/Median; ứng dụng
sẽ nêu tên cột và trang tính. Cột trống hoàn toàn cũng được thông báo.
Chọn các cột xử lý ô trống riêng cho từng trang. Mean/Median có thể tạo điểm
thập phân trên thang số nguyên; ứng dụng cảnh báo tên cột để thầy/cô kiểm tra.

## Lọc và tải kết quả

Có thể tích **Loại giá trị bất thường (IQR)** và chọn hệ số `k` từ 0.5 đến 5
(mặc định 1.5). Chọn các cột số IQR riêng cho từng trang; mặc định là câu hỏi
dạng số đã chọn ở phần sàng lọc. Bấm **Xem trước số dòng IQR sẽ loại** để xem
số dòng dự kiến bị loại trước khi áp dụng. Cột có IQR bằng 0 được cảnh báo vì
các giá trị khác ngưỡng có thể bị loại; ứng dụng không tự đổi thuật toán.
Cùng một hệ số áp dụng cho cả file; `k` nhỏ hơn thường lọc nhiều dòng hơn.

Bấm **Làm sạch dữ liệu** để xem tổng số dòng trước/sau, tổng dòng bị loại, tỉ lệ
giữ lại, số phiếu bị lọc, dòng thiếu dữ liệu đã xóa, số dòng ngoại lai đã xóa,
số ô đã điền và kết quả riêng từng trang. Bấm **Tải file Excel đã làm sạch** để
tải workbook có đủ trang tính theo tên và thứ tự ban đầu; trang không chọn được
giữ nguyên.

Có thể chọn thêm **Tải file gốc đối chiếu (tô đỏ dòng bị loại)**. File bổ sung
giữ nguyên dữ liệu gốc và tô đỏ toàn bộ dòng bị loại bởi sàng lọc, tùy chọn xóa
dòng thiếu dữ liệu hoặc IQR; dữ liệu không bị mất khỏi bản đối chiếu.

File tải về giữ dữ liệu dạng bảng; định dạng ô, biểu đồ hoặc công thức của file
gốc không được giữ lại. Chọn file khác sẽ xóa kết quả cũ và bắt đầu lại. File
gốc luôn được giữ nguyên.

## Trực quan hóa biểu đồ

Trong tab **Trực quan hóa biểu đồ**, chọn nguồn dữ liệu, trang tính và biến số
để xem phân phối hoặc biểu đồ nhân khẩu học. Với heatmap, chọn các biến đưa vào
tương quan; bỏ mã định danh, tuổi hoặc cột không thuộc nội dung phân tích nếu
không muốn đưa vào. Tải biểu đồ bằng nút PNG hoặc SVG.

## Xuất báo cáo nghiên cứu

Trong tab **Xuất báo cáo nghiên cứu**, chọn nguồn/trang và các biến dùng trong
thống kê mô tả, tương quan. Chọn thêm các câu hỏi thuộc cùng thang đo để tính
Cronbach’s Alpha. Nếu có câu nghịch, xác nhận câu cần đảo và nhập cận dưới/cận
trên của thang điểm; ứng dụng dùng công thức `min + max - điểm`. Cặp thuận/nghịch
đã chọn ở tab làm sạch được gợi ý nhưng không tự áp dụng nếu chưa xác nhận.

Báo cáo Word/Excel gồm tóm tắt dữ liệu, phương pháp xử lý đã ghi nhận, bảng số
liệu, nhận xét cơ bản và biểu đồ minh họa. Phần phương pháp được tạo tự động;
hãy kiểm tra và chỉnh sửa trước khi đưa vào nghiên cứu.

