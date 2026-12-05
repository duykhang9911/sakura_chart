# Chức năng Sakura Chart

Ứng dụng gồm bốn tab; người dùng chọn các trang tính cần làm sạch. Trang không
chọn được giữ nguyên trong file tải xuống; phép tính được thực hiện riêng trong
từng trang được chọn.

## Tải lên & tổng quan

- Nhận file Excel `.xlsx` và `.xls`, đọc tất cả trang tính theo thứ tự ban đầu.
- Có thể chọn nhiều file để ghép; chọn riêng trang tính và cột mã của từng file.
- Phát hiện ID trùng riêng từng nguồn. Có thể tự xem các bản ghi để chọn dòng
  giữ lại, hoặc chọn tự động giữ dòng đầu/cuối; báo số dòng bị loại.
- Hỗ trợ Inner, Left và Outer Join; phân biệt cột trùng tên bằng hậu tố nguồn.
- Hiển thị các giá trị mâu thuẫn theo ID và trường; cho phép loại dòng mâu thuẫn
  hoặc ưu tiên nguồn do người dùng chọn, đồng thời bổ sung giá trị bị trống.
- Báo số dòng trước/sau ghép, dòng nguồn không dùng và dòng có mâu thuẫn.
- Tải workbook kết quả `.xlsx` hoặc workbook nguồn đối chiếu có tô đỏ toàn bộ
  dòng không xuất hiện trong kết quả ghép.
- Với từng trang, hiển thị tên, số dòng, số cột, kiểu dữ liệu, 10 dòng đầu và
  số lượng/tỷ lệ ô trống theo cột.
- Giữ lại trang tính rỗng trong file xuất.
- Báo lỗi bằng tiếng Việt khi file rỗng, không đọc được hoặc không có dữ liệu.

## Làm sạch dữ liệu

- Mặc định chọn tất cả trang tính, có thể bỏ chọn những trang không cần làm sạch.
- Chọn thủ công cột câu hỏi và các cặp câu thuận/nghịch theo từng trang.
- Có thể bật/tắt riêng ba quy tắc: đáp án đồng loạt, chuỗi lặp ít nhất ba lần,
  và cặp thuận/nghịch có cùng điểm 4 hoặc 5 trên thang 1–5.
- Sàng lọc chạy trên dữ liệu gốc trước khi điền ô trống và IQR; một dòng khớp
  nhiều quy tắc chỉ bị loại một lần.

- **Mean / Median:** điền giá trị cho cột số; bỏ qua và nêu tên cột chữ.
- **Mode:** mặc định điền cột số; người dùng có thể chọn thêm cột chữ.
- **Xóa dòng:** loại dòng có ít nhất một ô khuyết thiếu.
- **IQR:** chọn cột số riêng theo trang (mặc định là câu hỏi số đã chọn), xem
  trước số dòng bị loại và cảnh báo khi IQR bằng 0; hệ số mặc định `k = 1.5`.
- Báo số dòng trước/sau, tổng dòng bị loại, tỉ lệ giữ lại, số phiếu bị lọc,
  dòng thiếu dữ liệu đã xóa, dòng ngoại lai đã xóa và ô trống đã điền; có tổng
  file lẫn chi tiết từng trang.
- Tải workbook đã làm sạch hoặc workbook gốc đối chiếu có tô đỏ toàn bộ dòng bị
  loại; dữ liệu gốc trong phiên không bị ghi đè.

## Trực quan hóa biểu đồ

- Chọn dữ liệu gốc, đã làm sạch hoặc đã ghép trong phiên.
- Vẽ histogram có KDE và boxplot cho biến định lượng.
- Vẽ heatmap tương quan Pearson hoặc Spearman và biểu đồ nhân khẩu học dạng cột/tròn.
- Tải trực tiếp từng biểu đồ dạng PNG hoặc SVG.

## Báo cáo nghiên cứu

- Tạo thống kê mô tả, ma trận tương quan, Cronbach’s Alpha tùy chọn, tóm tắt
  làm sạch/ghép và nhận xét tự động cơ bản.
- Chọn biến số dùng trong thống kê/tương quan; có thể đảo điểm các câu nghịch
  đã chọn bằng cận thang đo khai báo. Alpha âm được cảnh báo.
- Báo cáo Word/Excel nêu phương pháp xử lý dữ liệu; nội dung tự động cần nhà
  nghiên cứu kiểm tra và chỉnh sửa.

Giới hạn phương pháp: quy tắc cặp thuận/nghịch chỉ đánh dấu cùng điểm 4 hoặc 5
trên thang 1–5; ví dụ 1/1 không bị đánh dấu.
- Xuất Word hoặc Excel nhiều sheet; báo cáo có các biểu đồ minh họa phù hợp.
- Tệp báo cáo được tạo trong bộ nhớ và tải trực tiếp từ giao diện.

