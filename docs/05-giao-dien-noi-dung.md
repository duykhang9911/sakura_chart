Đọc file này để biết: bố cục, lời trên giao diện và thông báo khi có lỗi.

# Giao diện và nội dung

Mọi nhãn, nút và thông báo viết bằng tiếng Việt đơn giản, không dùng từ như
“DataFrame”, “NaN” hoặc “exception”.

## Tab và nhãn

1. **Tải lên & tổng quan:** “Chọn file Excel”, tên file, danh sách trang tính;
   trong từng trang hiển thị “Số dòng”, “Số cột”, “10 dòng đầu”, “Ô trống theo cột”.
   Phần “Ghép và đối chiếu nhiều file” cho phép chọn nhiều file, trang tính,
   cột mã, cách ghép, cách bỏ mã trùng (xem các dòng ứng viên để tự chọn,
   hoặc giữ đầu/cuối) và cách giải quyết thông tin mâu thuẫn; hiển thị báo cáo
   gồm dòng nguồn không dùng và dòng có mâu thuẫn. Hai nút tải kết quả và file
   nguồn đối chiếu (tô đỏ dòng bị loại) nằm cạnh nhau phía trên phần xem trước.
2. **Làm sạch dữ liệu:** chọn trang tính; với từng trang, chọn các cột câu hỏi
   và cặp câu thuận/nghịch. Bật/tắt ba quy tắc sàng lọc riêng: đáp án đồng loạt,
   chuỗi lặp, câu thuận/nghịch cùng điểm cao. Chọn cột áp dụng cho cách xử lý
   ô trống; Mode mặc định chỉ chọn cột số, còn Xóa dòng mặc định chọn mọi cột.
   IQR cho chọn cột số, xem trước số dòng bị loại và cảnh báo IQR bằng 0.
   Sau đó bấm “Làm sạch dữ liệu” để xem chỉ số dòng trước/sau, dòng bị loại, tỉ lệ giữ lại,
   lý do loại và ô đã điền. Hai nút tải file sạch và file gốc đối chiếu (tô đỏ
   dòng bị loại) nằm cạnh nhau trước phần chi tiết từng trang.

3. **Trực quan hóa biểu đồ:** chọn nguồn dữ liệu, trang tính, biến định lượng
   để xem histogram/KDE và boxplot; chọn Pearson hoặc Spearman để xem heatmap;
   chọn biến phân loại và kiểu cột/tròn. Có nút tải PNG/SVG.
4. **Xuất báo cáo nghiên cứu:** nhập tiêu đề, chọn nguồn/trang và các câu hỏi số
   để tính Cronbach’s Alpha (tùy chọn), đánh dấu câu nghịch và khai báo cận thang
   điểm; chọn biến dùng trong thống kê/tương quan; xem tóm tắt xử lý,
   nhận xét và biểu đồ; tải báo cáo Word hoặc Excel nhiều sheet.

## Giải thích dễ hiểu

- **Mean:** điền số trung bình của cột; chỉ dùng cho cột số.
- **Median:** điền số ở giữa khi xếp các số từ nhỏ đến lớn; chỉ dùng cho cột số.
- **Mode:** điền giá trị xuất hiện nhiều nhất; mặc định chọn cột số, có thể chọn
  thêm cột chữ.
- **IQR:** chỉ tính trên cột số đã chọn (mặc định là câu hỏi số được chọn);
  `k` mặc định 1.5, giới hạn từ 0.5 đến 5. Xem trước số dòng bị loại. Khi IQR
  bằng 0, các giá trị khác ngưỡng có thể bị loại; ứng dụng cảnh báo và không
  tự đổi phương pháp.
- **Câu thuận/nghịch:** chỉ cặp cùng điểm 4 hoặc 5 trên thang 1–5 bị đánh dấu;
  điểm 1/1, 2/2 và 3/3 không bị đánh dấu theo giới hạn quy tắc hiện tại.
- **Cronbach’s Alpha:** câu nghịch được đảo bằng `min + max - điểm` sau khi chọn
  câu và khai báo cận thang đo. Alpha âm sẽ được cảnh báo; không tự đoán câu
  nghịch hoặc cận thang.
- Thống kê mô tả và tương quan chỉ dùng biến số được chọn; bỏ mã định danh/tuổi
  nếu không thuộc nội dung phân tích.

Cách xử lý ô trống và hệ số `k` áp dụng cho các trang được chọn; dữ liệu không
bị gộp giữa các trang. Trang tính rỗng vẫn được giữ trong file tải xuống.

## Giải thích sàng lọc phiếu

- **Đáp án đồng loạt:** bỏ phiếu nếu có ít nhất hai câu đã trả lời và các câu đã
  trả lời đều cùng một đáp án. Ô trống được bỏ qua.
- **Chuỗi lặp:** bỏ phiếu nếu câu trả lời cho toàn bộ cột đã chọn đều có mặt và
  cả chuỗi lặp một mẫu ít nhất ba lần liên tiếp.
- **Câu thuận/nghịch:** người dùng tự chọn từng cặp. Trên thang 1–5, bỏ phiếu
  nếu ít nhất một cặp có cùng điểm 4 hoặc 5.
- Quy tắc chạy trên dữ liệu gốc trước khi điền ô trống và lọc IQR. Nếu một phiếu
  khớp nhiều quy tắc, chỉ xóa một lần; số liệu theo nguyên nhân có thể chồng lặp.
- Các hộp tích sàng lọc mặc định tắt để không loại phiếu nếu người dùng chưa chọn.
- Cột câu hỏi được xét theo thứ tự xuất hiện trong bảng. Chỉ chọn cột khảo sát;
  không chọn mã phiếu, tuổi hoặc thông tin không phải câu hỏi.

## Tình huống và thông báo

| Tình huống | Thông báo tiếng Việt |
|---|---|
| Chưa chọn file | “Vui lòng chọn file Excel để bắt đầu.” |
| File rỗng | “File không có dữ liệu. Hãy chọn file Excel có nội dung.” |
| Định dạng sai hoặc file hỏng | “Không đọc được file. Hãy chọn file .xlsx hoặc .xls hợp lệ.” |
| Không có dòng hoặc cột | “File không có dòng dữ liệu hoặc không có cột để xử lý.” |
| Không có ô trống | “Dữ liệu không có ô trống; bạn vẫn có thể lọc giá trị bất thường.” |
| Mean/Median chưa chọn cột số | “Chưa chọn cột số để điền theo cách đã chọn.” |
| Có cột chữ bị bỏ qua | “Đã bỏ qua các cột không phải dạng số: [tên cột].” |
| Cột trống hoàn toàn | “Cột [tên cột] trống hoàn toàn nên không thể điền.” |
| Bật IQR nhưng chưa chọn cột số | “Chưa chọn cột số để lọc giá trị bất thường.” |
| IQR bằng 0 | Cảnh báo tên cột và số dòng dự kiến bị loại; người dùng kiểm tra trước khi áp dụng |
| Mean/Median có thể tạo điểm lẻ | Cảnh báo tên cột dạng số nguyên; người dùng kiểm tra thang điểm |
| Một trang không có cột số | Nêu tên trang tính và thông báo không có cột số để xử lý |
| Một trang rỗng | Nêu tên trang tính; giữ trang này trong file tải xuống |
| Không chọn trang nào để làm sạch | “Hãy chọn ít nhất một trang tính cần làm sạch.” |
| Chưa chọn đủ cột câu hỏi | Báo cần ít nhất hai câu cho đáp án đồng loạt và sáu câu cho chuỗi lặp |
| Chưa chọn cặp câu thuận/nghịch | Báo rằng quy tắc này được bỏ qua cho trang đó |
| Cặp câu thuận/nghịch thiếu cột hoặc trùng cột | Yêu cầu chọn đủ hai cột khác nhau trước khi chạy quy tắc |
| Trang tính không được chọn | Báo/ghi rõ trang được giữ nguyên trong file tải xuống |
| Chưa chọn đủ hai file để ghép | “Cần ít nhất hai file Excel hợp lệ để ghép.” |
| Không đọc được file ghép | Nêu tên file không đọc được và đề nghị kiểm tra định dạng/nội dung |
| Chưa chọn cột mã trong mọi file | “Hãy chọn cột mã định danh cho từng file.” |
| Cột mã có ô trống | Nêu tên nguồn có mã trống; yêu cầu bổ sung mã để tránh ghép nhầm |
| Mã bị lặp trong một file | Báo số dòng trùng bị loại riêng cho từng nguồn |
| Có trường mâu thuẫn | Hiển thị mã, tên trường, nguồn và giá trị khác nhau; áp dụng lựa chọn bỏ dòng hoặc ưu tiên nguồn chính |
