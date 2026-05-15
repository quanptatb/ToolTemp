# Rủi Ro Và Việc Cần Làm

Ngày rà soát: 2026-05-14

## Rủi ro chính

| Mức | Vấn đề | Bằng chứng | Tác động | Đề xuất |
| --- | --- | --- | --- | --- |
| Đã xử lý | Template BIZEN đổi sang sheet riêng | Code đã dùng `B1`, `B2`, `B3` theo workbook `Mẫu kiểm thực.xlsx` hiện tại | Cần test lại bằng file BIZEN thật | Giữ theo mẫu mới, không dùng sheet `B2 + 3` |
| Cao | File NCC gần như trống | Workbook NCC chỉ có sheet `Nhà cung cấp`, 1 dòng x 1 cột, header `ID` | B1 sẽ không điền được tên NCC, địa chỉ, chứng từ, người giao | Cập nhật file NCC đúng cấu trúc cột B-K như code đang đọc |
| Trung bình | Chưa có folder `Excel/` | Batch đọc `input_dir = Path("Excel")`, nhưng thư mục chưa tồn tại | `--batch` sẽ báo không tìm thấy file | Tạo folder `Excel/` hoặc cập nhật README hướng dẫn |
| Trung bình | README chưa đủ hướng dẫn | README chỉ có `# ToolTemp` | Người vận hành khó biết cách chạy tool | Viết lại README theo web/batch/template/input/output |
| Trung bình | Không có test tự động | Chưa thấy test files | Dễ hỏng khi sửa logic Excel | Thêm test cho parse, aggregate, filename, upload parser |
| Thấp | `main.py` quá lớn | 1.967 dòng, chứa xử lý Excel, web UI, server, CLI | Khó bảo trì lâu dài | Tách module khi bắt đầu sửa lớn |
| Thấp | HTML/CSS inline trong Python | `index_html` và `bizen_html` nằm trong `main.py` | Khó chỉnh UI | Tách template/static nếu UI tiếp tục phát triển |

## Việc cần làm trước khi sửa tiếp

1. Cung cấp ít nhất một file BOM đi chợ mẫu và một file BIZEN mẫu để test.
2. Kiểm thử template kiểm thực mới với file BIZEN thật, đặc biệt B1 khi dữ liệu bảng I nhiều dòng.
3. Bổ sung dữ liệu NCC thật vào `mẫu/BIZEN - CATERING_Nhà cung cấp_Lưới.xlsx` nếu cần tự tra NCC.
4. Quyết định có cần giữ toàn bộ code trong `main.py` hay cho phép tách module.
5. Chuẩn hóa README và quy trình chạy tool cho máy khác.

## Checklist trước khi bàn giao mỗi lần sửa

- [ ] Không phá đường dẫn tiếng Việt: `mẫu/`, `Đã gộp/`.
- [ ] Không ghi đè file output đang mở; giữ fallback `- mới` nếu PermissionError.
- [ ] Chạy compile Python.
- [ ] Chạy help CLI.
- [ ] Nếu có file mẫu, chạy thử luồng bị sửa.
- [ ] Ghi tóm tắt vào `history/`.
