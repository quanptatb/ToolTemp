# Lịch Sử Chỉnh Sửa ToolTemp

File này dùng để ghi lại tóm tắt các chỉnh sửa theo từng yêu cầu bạn giao cho Codex.

## Quy ước ghi log

Mỗi lần sửa nên ghi:

- Ngày giờ:
- Yêu cầu gốc:
- File đã sửa:
- Tóm tắt thay đổi:
- Lệnh kiểm thử đã chạy:
- Kết quả:
- Ghi chú/rủi ro còn lại:

## 2026-05-14 - Rà soát dự án và tạo thư mục plan/history

Yêu cầu gốc:

- Đọc lại toàn bộ dự án.
- Liệt kê lại trong thư mục `plan` để có tài liệu điền plan dạng Markdown.
- Tạo thư mục `history` để ghi lại tóm tắt chỉnh sửa theo các yêu cầu sau.

File/thư mục đã tạo:

- `plan/00_README.md`
- `plan/01_TONG_QUAN_DU_AN.md`
- `plan/02_KE_HOACH_KY_THUAT.md`
- `plan/03_TEMPLATE_PLAN_CONG_VIEC.md`
- `plan/04_RUI_RO_VA_VIEC_CAN_LAM.md`
- `history/HISTORY.md`

Tóm tắt rà soát:

- Dự án là tool Python dùng `openpyxl` để xử lý Excel BOM và biểu mẫu kiểm thực.
- `main.py` là file chính, gồm 1.967 dòng, chứa web server, HTML UI, xử lý Excel và CLI.
- Có hai luồng chính: BOM đi chợ và kiểm thực BIZEN.
- Đã phát hiện và xử lý rủi ro sheet template BIZEN: code hiện dùng `B2` và `B3` riêng theo template mới.
- File NCC hiện gần như trống nên không tra được thông tin nhà cung cấp thực tế.

Lệnh kiểm thử đã chạy:

- `./.venv/bin/python -m py_compile main.py`
- `./.venv/bin/python main.py --help`

Kết quả:

- Compile Python pass.
- CLI help pass.

## 2026-05-14 - Cập nhật template kiểm thực mới và bỏ DOCX

Yêu cầu gốc:

- Bỏ file `.docx`, chỉ giữ tài liệu `.md`.
- Đọc lại `mẫu/Mẫu kiểm thực.xlsx` và điền thông tin theo logic ban đầu nhưng theo mẫu mới.
- Với B1, khi thêm 1 dòng vào bảng I thì bảng II phải bị đẩy xuống 1 dòng và giữ định dạng mẫu.

File/thư mục đã sửa:

- `main.py`
- `plan/00_README.md`
- `plan/01_TONG_QUAN_DU_AN.md`
- `plan/02_KE_HOACH_KY_THUAT.md`
- `plan/04_RUI_RO_VA_VIEC_CAN_LAM.md`
- `history/HISTORY.md`
- `history/2026-05-14-ra-soat-du-an.md`

Tóm tắt thay đổi:

- Đã xóa các file `.docx` trong `plan` và `history`.
- Cập nhật logic BIZEN dùng template mới có sheet riêng `B1`, `B2`, `B3`.
- B1 giờ chèn dòng dữ liệu vào bảng I tại dòng 18, giữ dòng trống gốc và đẩy bảng II xuống theo số dòng được điền.
- Thêm xử lý dịch chuyển merged cells khi chèn dòng vì `openpyxl.insert_rows()` không tự dịch merged ranges ổn định với template này.
- B2 và B3 được sinh thành hai sheet riêng trong file output, giữ style từ dòng dữ liệu mẫu của từng sheet.
- Cập nhật UI text từ `B1 + B2+3` thành `B1 + B2 + B3`.

Lệnh kiểm thử đã chạy:

- `./.venv/bin/python -m py_compile main.py`
- `./.venv/bin/python main.py --help`
- Tạo workbook BIZEN mẫu trong bộ nhớ và gọi `process_bizen_bytes()`.

Kết quả:

- Compile Python pass.
- CLI help pass.
- Output kiểm thử có các sheet `B1`, `B2`, `B3`.
- Với 2 dòng nguyên liệu test, B1 điền dòng 18-19 và bảng II bắt đầu ở dòng 27, tức đã bị đẩy xuống 2 dòng.
- Dòng đánh số của bảng II được chuyển từ công thức sang số tĩnh sau khi bị đẩy dòng.

Ghi chú/rủi ro còn lại:

- Cần test thêm bằng file BIZEN thật của người dùng để xác nhận đủ nghiệp vụ.
- File NCC hiện cần dữ liệu đúng cấu trúc nếu muốn điền đầy đủ nhà cung cấp.
