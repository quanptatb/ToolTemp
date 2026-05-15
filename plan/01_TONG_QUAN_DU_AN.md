# Tổng Quan Dự Án ToolTemp

Ngày rà soát: 2026-05-14

## Mục đích dự án

ToolTemp là công cụ Python xử lý file Excel BOM phục vụ bếp/catering. Dự án có hai luồng chính:

1. Định dạng BOM đi chợ để in A4.
2. Tạo biểu mẫu kiểm thực BIZEN từ file BOM/Pivot table.

## Cấu trúc hiện tại

| Đường dẫn | Vai trò |
| --- | --- |
| `main.py` | File chính, chứa toàn bộ xử lý Excel, web UI, HTTP handler và CLI. |
| `requirements.txt` | Khai báo dependency duy nhất: `openpyxl==3.1.5`. |
| `README.md` | README rất ngắn, hiện chỉ có tiêu đề `# ToolTemp`. File mã hóa UTF-16 LE. |
| `Logo_com/Zamil.png` | Logo PNG kích thước 148x72. Hiện chưa thấy code đang dùng logo này. |
| `mẫu/BIZEN - CATERING_Nhà cung cấp_Lưới.xlsx` | File tra cứu nhà cung cấp. Hiện chỉ có sheet `Nhà cung cấp`, 1 dòng x 1 cột, header `ID`. |
| `mẫu/Mẫu kiểm thực.xlsx` | File template kiểm thực. Có các sheet `B1`, `B2`, `B3`, `B4`, `B5`. |
| `Đã gộp/` | Thư mục đầu ra batch. Hiện chưa có file dữ liệu, chỉ có `.DS_Store`. |
| `.venv/` | Virtualenv cục bộ có `openpyxl`; Python hệ thống chưa có `openpyxl`. |
| `__pycache__/` | Cache Python, không phải source. |

## Các điểm vào chương trình

| Chế độ | Lệnh | Mô tả |
| --- | --- | --- |
| Web mặc định | `./.venv/bin/python main.py` | Mở web local ở `127.0.0.1:8000`, tự mở trình duyệt. |
| Web không mở browser | `./.venv/bin/python main.py --no-browser` | Chạy web server nhưng không tự mở trình duyệt. |
| Chọn host/port | `./.venv/bin/python main.py --host 0.0.0.0 --port 8000` | Cho phép truy cập qua host/port tùy chọn. |
| Batch | `./.venv/bin/python main.py --batch` | Đọc file `.xlsx/.xlsm` trong thư mục `Excel/`, lưu vào `Đã gộp/`. |
| Help | `./.venv/bin/python main.py --help` | In hướng dẫn CLI. Đã kiểm tra chạy được. |

## Route web

| Route | Method | Chức năng |
| --- | --- | --- |
| `/` hoặc `/index.html` | GET | Trang upload định dạng BOM đi chợ. |
| `/bizen` | GET | Trang upload kiểm thực BIZEN. |
| `/health` | GET | Health check trả về `OK`. |
| `/format` | POST | Nhận Excel, định dạng BOM đi chợ, trả file Excel. |
| `/bizen-format` | POST | Nhận Excel BIZEN, tạo file kiểm thực; nhiều công ty thì trả ZIP. |

## Luồng BOM đi chợ

Các hàm chính:

- `format_workbook_bytes(file_bytes, filename)`: validate file, mở workbook, xử lý sheet active, trả bytes Excel.
- `process_sheet(ws, file_path)`: gom ngày, lấy tên bếp từ tên file, sort/gộp nhóm, chèn dòng tiêu đề, áp layout in.
- `sort_rows_by_groups(ws, max_row, max_col)`: điền giá trị bị merge rỗng, sort theo khách hàng, ca, số lượng, món.
- `merge_group_columns(ws, max_row)`: merge lại các cột nhóm: mã khách hàng, ca, số lượng, tên món.
- `apply_print_layout(ws, max_row, max_col, title_text)`: ẩn cột phụ, chỉnh font/border/width, freeze panes, filter, print area, A4 portrait, fit 1 trang.

Cột dữ liệu BOM đang giả định:

| Cột | Ý nghĩa |
| --- | --- |
| A | No. |
| B | Ngày |
| C | Mã khách hàng |
| D | Ca |
| E | Số lượng |
| F | Tên món ăn |
| H | Khối lượng định mức |
| J | Khối lượng đi chợ |

## Luồng kiểm thực BIZEN

Các hàm chính:

- `process_bizen_bytes(file_bytes, filename)`: validate file, parse BOM, load nhà cung cấp, tạo Excel/ZIP đầu ra.
- `parse_bizen_data(file_bytes)`: đọc BOM, gom theo `ma_kh`, tạo dữ liệu nguyên liệu và món ăn theo công ty.
- `_aggregate_ingredients(bom_rows)`: gom nguyên liệu theo tên NVL, cộng khối lượng đi chợ.
- `_aggregate_dishes(bom_rows)`: gom món theo ca, tên món, số lượng; tạo danh sách nguyên liệu chính.
- `load_supplier_data()`: đọc file NCC để tra thông tin nhà cung cấp theo tên nguyên liệu.
- `build_b1_from_template(...)`: tạo sheet B1 từ template.
- `build_b2_from_template(...)` và `build_b3_from_template(...)`: tạo sheet B2, B3 từ template mới.
- `_build_company_workbook(...)`: ghép B1, B2, B3 vào một workbook cho từng công ty.

## Kiểm tra đã chạy

- `./.venv/bin/python -m py_compile main.py`: pass.
- `./.venv/bin/python main.py --help`: pass.
- Đọc metadata workbook mẫu bằng `openpyxl`: pass khi dùng `.venv`.

## Ghi chú quan trọng

- Dự án hiện không phải git repository.
- Chưa có thư mục `Excel/` mặc định cho batch.
- Chưa thấy test tự động.
- Toàn bộ HTML/CSS/JS đang nằm trực tiếp trong `main.py`.
