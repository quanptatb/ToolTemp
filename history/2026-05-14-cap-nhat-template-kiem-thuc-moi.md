# 2026-05-14 - Cập Nhật Template Kiểm Thực Mới

## Yêu cầu

Bỏ file DOCX, chỉ giữ Markdown. Đọc lại `Mẫu kiểm thực.xlsx`, điền biểu mẫu theo logic ban đầu nhưng theo template mới. Riêng B1 phải chèn dòng vào bảng I và đẩy bảng II xuống, giữ định dạng mẫu.

## Kết quả

- Đã xóa toàn bộ file `.docx` trong `plan` và `history`.
- `main.py` đã dùng sheet `B1`, `B2`, `B3` riêng theo template mới.
- B1 dùng cơ chế chèn dòng tại dòng 18, tự đẩy bảng II xuống theo số dòng dữ liệu bảng I.
- B2 và B3 được sinh riêng, sau đó ghép vào cùng workbook output.

## Kiểm thử

- `./.venv/bin/python -m py_compile main.py`: pass.
- `./.venv/bin/python main.py --help`: pass.
- Test bằng workbook BIZEN mẫu trong bộ nhớ: pass.

## Ghi chú

Cần test lại bằng file BIZEN thật để xác nhận layout cuối cùng trong Excel/print preview.
