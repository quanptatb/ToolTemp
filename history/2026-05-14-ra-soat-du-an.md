# 2026-05-14 - Rà Soát Dự Án

## Yêu cầu

Đọc lại toàn bộ dự án, tạo thư mục `plan` để điền plan dạng Markdown và thư mục `history` để ghi lại tóm tắt chỉnh sửa.

## Kết quả

Đã tạo bộ tài liệu ban đầu trong `plan` và `history`.

## Ghi nhận kỹ thuật

- `main.py` chạy compile được.
- CLI `--help` chạy được.
- Dự án không phải git repository.
- Python hệ thống chưa có `openpyxl`, nhưng `.venv` có thể dùng được.
- Workbook NCC hiện chỉ có dữ liệu tối thiểu, chưa đủ tra nhà cung cấp.
- Workbook template kiểm thực có sheet `B1`, `B2`, `B3`, `B4`, `B5`; code đã được chỉnh để dùng `B1`, `B2`, `B3` riêng.

## Việc chưa làm

- Chưa sửa code vì yêu cầu hiện tại là đọc và lập tài liệu.
- Chưa test upload thực tế vì chưa có file Excel đầu vào mẫu trong dự án.
