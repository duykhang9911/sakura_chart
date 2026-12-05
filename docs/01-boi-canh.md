Đọc file này để biết: mục tiêu ứng dụng, người dùng và luồng sử dụng chính.

# Bối cảnh

## Mục tiêu

Ứng dụng chạy trên máy Windows tại localhost, giúp nhà nghiên cứu ghép, đối
chiếu và làm sạch file Excel khảo sát.
Dữ liệu chỉ xử lý trong phiên làm việc, không lưu cơ sở dữ liệu hay gửi ra ngoài.

## Người dùng và tác nhân

- Người dùng cuối là giáo viên văn làm nghiên cứu khoa học, không rành công nghệ.
- Tác nhân chính: nhà nghiên cứu, thao tác bằng trình duyệt.
- Tác nhân phụ: hệ thống xử lý, đọc Excel, ghép và làm sạch dữ liệu, xuất Excel.

## Luồng sử dụng

1. Tải lên file Excel `.xlsx` hoặc `.xls` và xem tổng quan từng trang tính.
2. Khi cần, chọn nhiều file để ghép theo cột mã, đối chiếu ID trùng và các thông tin mâu thuẫn.
3. Chọn trang tính cần làm sạch, chọn cột câu hỏi và quy tắc sàng lọc, rồi chọn cách xử lý ô trống và lọc IQR.
4. Xem số liệu và tải workbook về; trang không chọn được giữ nguyên, file gốc vẫn được giữ trong phiên.
