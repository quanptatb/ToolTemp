# Kế Hoạch Kỹ Thuật

Ngày tạo: 2026-05-14
Trạng thái: Bản nháp để điền tiếp

## 1. Mục tiêu

Mục tiêu hiện tại:

- [ ] Ổn định tool định dạng BOM đi chợ.
- [ ] Ổn định tool xuất kiểm thực BIZEN.
- [ ] Bổ sung tài liệu sử dụng rõ ràng cho người vận hành.
- [ ] Tách hoặc tổ chức lại code khi cần để dễ bảo trì.

## 2. Phạm vi hiện tại

Trong phạm vi:

- Xử lý file Excel `.xlsx` và `.xlsm`.
- Giao diện web local để upload và tải kết quả.
- Chế độ batch đọc từ thư mục `Excel/`, ghi vào `Đã gộp/`.
- Sinh file kiểm thực cho từng công ty; nhiều công ty trả ZIP.

Ngoài phạm vi tạm thời:

- Hệ thống đăng nhập/phân quyền.
- Lưu lịch sử upload trên server.
- Triển khai cloud/public internet.
- Database nhà cung cấp.

## 3. Yêu cầu vận hành

- Python chạy được virtualenv `.venv`.
- Cần dependency `openpyxl==3.1.5`.
- File template phải tồn tại tại `mẫu/Mẫu kiểm thực.xlsx`.
- File NCC phải tồn tại tại `mẫu/BIZEN - CATERING_Nhà cung cấp_Lưới.xlsx` nếu cần tra nhà cung cấp.
- File upload giới hạn 50 MB.

## 4. Luồng xử lý cần kiểm thử

| Mã | Luồng | Kỳ vọng | Trạng thái |
| --- | --- | --- | --- |
| T-001 | Upload BOM đi chợ một công ty | Trả file Excel đã format, in A4 dọc 1 trang | Chưa có file mẫu để test end-to-end |
| T-002 | Upload BOM đi chợ nhiều nhóm món | Sort và merge đúng nhóm khách hàng/ca/số lượng/món | Chưa test dữ liệu thực tế |
| T-003 | Batch với thư mục `Excel/` | Tạo file trong `Đã gộp/` | Chưa có thư mục/file input |
| T-004 | Upload BIZEN một công ty | Trả một file `KIỂM THỰC - <CÔNG TY> - <NGÀY>.xlsx` | Cần sửa/kiểm tra template sheet |
| T-005 | Upload BIZEN nhiều công ty | Trả ZIP chứa mỗi công ty một file | Cần dữ liệu mẫu |
| T-006 | NCC thiếu dữ liệu | Vẫn tạo biểu mẫu, các cột NCC để trống/default | Cần xác nhận nghiệp vụ |

## 5. Kế hoạch cải thiện đề xuất

| Ưu tiên | Việc cần làm | Lý do | Kết quả mong đợi |
| --- | --- | --- | --- |
| P0 | Đã sửa luồng BIZEN dùng template mới `B1`, `B2`, `B3` | Trước đó code kỳ vọng sheet `B2 + 3` | Cần test thêm bằng dữ liệu thật |
| P0 | Bổ sung file Excel mẫu input để test | Chưa thể kiểm thử end-to-end chính xác | Có bộ test thủ công hoặc tự động |
| P1 | Cập nhật README hướng dẫn cài/chạy/sử dụng | README hiện quá ngắn | Người khác tự chạy được tool |
| P1 | Tách code thành module: excel_format, bizen, web, cli | `main.py` 1.967 dòng khó bảo trì | Code dễ đọc và dễ test |
| P1 | Thêm validation schema cột input | Giảm lỗi âm thầm khi file sai format | Báo lỗi rõ cho người dùng |
| P2 | Tách HTML/CSS ra file template/static | Dễ chỉnh giao diện | Main code gọn hơn |
| P2 | Thêm unit test cho hàm parse/gom nhóm | Hạn chế regression khi sửa | Có test tự động |

## 6. Mẫu ghi plan cho yêu cầu mới

Tên yêu cầu:

Người yêu cầu:

Ngày nhận:

Mục tiêu:

Phạm vi sửa:

File dự kiến tác động:

Rủi ro:

Cách kiểm thử:

Kết quả hoàn thành:
