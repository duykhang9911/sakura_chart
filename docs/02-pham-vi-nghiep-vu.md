Đọc file này để biết: chức năng được phép, giới hạn và quy tắc xử lý dữ liệu.

# Phạm vi nghiệp vụ

## Tám chức năng được phép

1. Tải lên `.xlsx` hoặc `.xls` và đọc tất cả trang tính qua bộ chọn file.
2. Với từng trang tính, xem 10 dòng đầu, số dòng/cột, kiểu dữ liệu và ô trống mỗi cột.
3. Chọn toàn bộ hoặc một số trang tính cần làm sạch; trang không chọn giữ nguyên.
4. Chọn cột câu hỏi theo từng trang, rồi bật/tắt riêng ba quy tắc: đáp án đồng loạt, chuỗi lặp và cặp câu thuận/nghịch có cùng điểm cao.
5. Áp dụng cùng lựa chọn Mean, Median, Mode hoặc Xóa dòng cho các trang được chọn.
6. Lọc giá trị ngoại lai bằng IQR riêng trong từng trang được chọn, cho chỉnh `k`, mặc định 1.5.
7. Tải workbook `.xlsx` gồm mọi trang tính theo tên và thứ tự ban đầu; trang không chọn không bị thay đổi.
8. Ghép từ hai file Excel trở lên: chọn trang và cột mã riêng cho từng nguồn;
   tự xem và chọn dòng giữ lại theo từng ID trùng, hoặc chọn giữ dòng đầu/cuối;
   ghép Inner, Left hoặc Outer;
   xem các trường mâu thuẫn rồi loại dòng mâu thuẫn hoặc ưu tiên nguồn chính.
9. Vẽ biểu đồ phân phối, tương quan và nhân khẩu học; chọn biến dùng cho heatmap
   và tải biểu đồ PNG/SVG.
10. Tạo báo cáo Word hoặc Excel gồm thống kê mô tả, tương quan, Cronbach’s Alpha
    tùy chọn, tóm tắt làm sạch/ghép, nhận xét và biểu đồ minh họa.

## Ngoài phạm vi

Không thêm cách điền/lọc khác; thống kê suy luận, học máy hoặc kiểm định giả thuyết;
đăng nhập, lịch sử, cơ sở dữ liệu hay lưu file lên máy chủ; dịch vụ/API ngoài;
định dạng khác Excel; tự đổi kiểu, tên cột hoặc xóa cột; đóng gói `.exe`, Docker,
triển khai máy chủ; đa ngôn ngữ hoặc thay bố cục tab.
Không hỗ trợ mẫu báo cáo tùy biến hay phân tích ngoài thống kê mô tả, Pearson/
Spearman và Cronbach’s Alpha.
Không thêm tiêu chí sàng lọc thiên lệch ngoài ba quy tắc đã nêu; không tự đoán
cột câu hỏi hay cặp câu thuận/nghịch.

## Quy tắc xử lý

- Mean và Median chỉ điền cột số đã chọn. Cột chữ được giữ nguyên và báo tên
  cột bị bỏ qua; cảnh báo nếu giá trị điền có thể là số thập phân trên thang nguyên.
- Mode điền được mọi cột đã chọn; mặc định giao diện chọn cột số và cho phép
  thêm cột chữ. Nếu một cột trống hoàn toàn thì cảnh báo và giữ nguyên.
- Xóa dòng xét ô trống trong các cột đã chọn; mặc định giao diện chọn mọi cột.
- Đọc tất cả trang tính theo thứ tự ban đầu; nêu tên từng trang cho người dùng.
- Mặc định chọn toàn bộ trang tính. Cùng cách điền và hệ số `k` áp dụng cho
  mọi trang được chọn; cột điền và cột IQR được chọn riêng theo trang. Phép
  tính dùng riêng dữ liệu từng trang.
- Cột câu hỏi được người dùng chọn thủ công theo từng trang. Đáp án đồng loạt
  được xác định khi có ít nhất hai câu đã trả lời và mọi đáp án đã trả lời giống
  nhau; ô trống bị bỏ qua.
- Ba quy tắc sàng lọc mặc định tắt; người dùng chủ động bật từng quy tắc trước khi chạy.
- Chuỗi lặp được xác định khi tất cả câu đã chọn đều có trả lời và toàn bộ chuỗi,
  theo thứ tự cột trong bảng, là một chu kỳ dài từ 2 trở lên lặp liên tiếp ít
  nhất 3 lần.
- Cặp câu thuận/nghịch do người dùng chọn thủ công. Trên thang 1–5, một phiếu
  bị đánh dấu nếu có ít nhất một cặp cùng giá trị 4 hoặc 5.
- Sàng lọc chạy trên dữ liệu gốc trước khi điền ô trống rồi lọc IQR. Mỗi phiếu
  chỉ bị xóa một lần dù khớp nhiều quy tắc; số đếm theo nguyên nhân có thể trùng.
- Trong từng trang được chọn, điền ô trống trước khi lọc IQR. Tính Q1, Q3 riêng
  cho từng cột số được chọn; loại dòng nếu cột đó ngoài
  `[Q1 - k × IQR, Q3 + k × IQR]`. Mặc định giao diện chọn cột câu hỏi dạng số;
  cho xem trước số dòng bị loại và cảnh báo khi IQR bằng 0, không tự đổi thuật toán.
- Cặp câu thuận/nghịch chỉ đánh dấu cùng điểm 4 hoặc 5 trên thang 1–5; cặp 1/1,
  2/2 hoặc 3/3 không bị đánh dấu. Đây là giới hạn có chủ ý của quy tắc hiện tại.
- Thống kê mô tả, ma trận tương quan và heatmap chỉ dùng các biến số được chọn.
- Cronbach’s Alpha có thể đảo các câu nghịch được chọn bằng `min + max - điểm`;
  người dùng phải khai báo cận thang điểm. Alpha âm được cảnh báo, không tự đảo
  câu hoặc suy đoán cận.
- Giữ lại trang tính rỗng và tên/thứ tự của mọi trang trong file xuất.
- Trang không được chọn giữ nguyên dữ liệu trong file xuất.
- File xuất giữ dữ liệu dạng bảng; định dạng ô, biểu đồ hoặc công thức của file gốc không được bảo toàn.
- Ghép nhiều file làm trên bản sao của các trang tính đã chọn; không thay đổi file nguồn.
- Cột mã có thể mang tên khác nhau giữa các file, nhưng không được để trống. Tên cột mã trong kết quả lấy theo file đầu tiên.
- Mã trùng được phát hiện riêng trong từng nguồn; người dùng có thể xem các dòng ứng viên và chọn thủ công, hoặc giữ dòng đầu/cuối. Số dòng bị loại được báo theo từng file.
- Cột dữ liệu trùng tên được gắn hậu tố nguồn. Chỉ báo mâu thuẫn khi các nguồn cùng có giá trị không trống nhưng khác nhau cho cùng mã và trường.
- Khi ưu tiên nguồn chính, lấy giá trị từ nguồn người dùng chọn; nếu ô của nguồn này trống, bổ sung từ nguồn còn lại. Có thể chọn nguồn chính bất kỳ.
- Inner chỉ giữ mã có ở mọi file; Left giữ mã của file đầu tiên; Outer giữ mã từ mọi file. Với từ ba file, ghép tuần tự theo thứ tự tải lên.
- File ghép xuất thành workbook `.xlsx` có một trang dữ liệu kết quả.
- Luôn bắt đầu từ bản gốc; hiển thị số dòng trước/sau, số phiếu bị loại duy nhất,
  số lượt đánh dấu theo từng quy tắc và số dòng bị loại bởi IQR.
- Nếu không có cột số, Mean/Median không điền cột nào; báo điều đó bằng tiếng Việt.
