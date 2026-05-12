from copy import copy
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import quote, unquote
import argparse
import html
import sys
import webbrowser

# Cho phép chạy script trong thư mục này dù virtualenv được tạo ở máy khác.
for site_packages in (Path(__file__).resolve().parent / ".venv" / "lib").glob(
    "python*/site-packages"
):
    if site_packages.exists():
        sys.path.insert(0, str(site_packages))

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

# ===== THƯ MỤC INPUT/OUTPUT =====
input_dir = Path("Excel")
output_dir = Path("Đã gộp")
max_upload_bytes = 50 * 1024 * 1024

# ===== CỘT DỮ LIỆU =====
# A = No.
# B = Ngày
# C = Mã khách hàng
# D = Ca
# E = Số lượng
# F = Tên món ăn
# H = Khối lượng định mức
# J = Khối lượng đi chợ
col_ngay = 2
col_ma_kh = 3
col_ca = 4
col_so_luong = 5
col_ten_mon = 6
col_khoi_luong = 8
col_khoi_luong_di_cho = 10

source_start_row = 2
title_row = 1
header_row = 2
body_start_row = 3

title_font_size = 14
header_font_size = 8.5
body_font_size = 8

visible_column_widths = {
    "C": 10,
    "D": 5.5,
    "E": 6,
    "F": 15,
    "G": 18,
    "H": 7,
    "I": 8,
    "J": 9,
    "K": 5.5,
}

hidden_print_columns = ("A", "B", "L")


def normalized_value(raw_value, previous_value=None):
    if raw_value is None:
        return previous_value
    if isinstance(raw_value, str) and raw_value.strip() == "":
        return previous_value
    return raw_value


def key_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return " ".join(value.split()).casefold()
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return value


def format_date(value):
    if isinstance(value, (datetime, date)):
        return value.strftime("%d/%m/%Y")
    if value is None:
        return ""
    return str(value)


def collect_date_text(ws, start_row, max_row):
    dates = []
    seen = set()

    for row in range(start_row, max_row + 1):
        value = ws.cell(row, col_ngay).value
        text = format_date(value)
        if text and text not in seen:
            seen.add(text)
            dates.append((value, text))

    if not dates:
        return ""
    if len(dates) == 1:
        return dates[0][1]

    sortable_dates = [item for item in dates if isinstance(item[0], (datetime, date))]
    if len(sortable_dates) == len(dates):
        sortable_dates.sort(key=lambda item: item[0])
        return f"{sortable_dates[0][1]} - {sortable_dates[-1][1]}"

    return ", ".join(text for _, text in dates[:3])


def kitchen_name_from_file(file_path):
    name = file_path.stem.replace("_", " ").replace("-", " ")
    name = " ".join(name.split())
    if name.casefold().startswith("bom "):
        name = name[4:].strip()
    if name:
        name = name[:1].upper() + name[1:]
    return name or file_path.stem


def unmerge_group_columns(ws, start_row):
    for merged_range in list(ws.merged_cells.ranges):
        is_group_column = (
            merged_range.min_col == merged_range.max_col
            and merged_range.min_col in (col_ma_kh, col_ca, col_so_luong, col_ten_mon)
        )
        if is_group_column and merged_range.min_row >= start_row:
            ws.unmerge_cells(str(merged_range))


def sort_rows_by_groups(ws, max_row, max_col):
    rows = []
    prev_company = None
    prev_shift = None
    prev_quantity = None
    prev_dish = None
    customer_order = {}
    shift_order = {}
    dish_order = {}

    for row_idx in range(source_start_row, max_row + 1):
        values = [ws.cell(row_idx, col).value for col in range(1, max_col + 1)]

        prev_company = normalized_value(values[col_ma_kh - 1], prev_company)
        prev_shift = normalized_value(values[col_ca - 1], prev_shift)
        prev_quantity = normalized_value(values[col_so_luong - 1], prev_quantity)
        prev_dish = normalized_value(values[col_ten_mon - 1], prev_dish)

        values[col_ma_kh - 1] = prev_company
        values[col_ca - 1] = prev_shift
        values[col_so_luong - 1] = prev_quantity
        values[col_ten_mon - 1] = prev_dish

        customer_key = key_value(prev_company)
        shift_key = (customer_key, key_value(prev_shift))
        dish_key = (*shift_key, key_value(prev_quantity), key_value(prev_dish))

        customer_order.setdefault(customer_key, len(customer_order))
        shift_order.setdefault(shift_key, len(shift_order))
        dish_order.setdefault(dish_key, len(dish_order))

        rows.append(
            {
                "values": values,
                "row_idx": row_idx,
                "customer_key": customer_key,
                "shift_key": shift_key,
                "dish_key": dish_key,
            }
        )

    rows.sort(
        key=lambda item: (
            customer_order[item["customer_key"]],
            shift_order[item["shift_key"]],
            dish_order[item["dish_key"]],
            item["row_idx"],
        )
    )

    for new_row, item in enumerate(rows, start=source_start_row):
        for col, value in enumerate(item["values"], start=1):
            ws.cell(new_row, col).value = value
        ws.cell(new_row, 1).value = new_row - source_start_row + 1


def set_center(ws, row, col):
    ws.cell(row, col).alignment = Alignment(horizontal="center", vertical="center")


def merge_group_columns(ws, max_row):
    companies = {
        row: ws.cell(row, col_ma_kh).value for row in range(body_start_row, max_row + 1)
    }
    shifts = {row: ws.cell(row, col_ca).value for row in range(body_start_row, max_row + 1)}
    quantities = {
        row: ws.cell(row, col_so_luong).value
        for row in range(body_start_row, max_row + 1)
    }
    dishes = {
        row: ws.cell(row, col_ten_mon).value for row in range(body_start_row, max_row + 1)
    }

    company_start = body_start_row
    current_company = companies[body_start_row]
    for row in range(body_start_row + 1, max_row + 2):
        company = companies[row] if row <= max_row else None
        if company != current_company:
            company_end = row - 1
            if company_start < company_end:
                ws.merge_cells(
                    start_row=company_start,
                    start_column=col_ma_kh,
                    end_row=company_end,
                    end_column=col_ma_kh,
                )
            set_center(ws, company_start, col_ma_kh)
            current_company = company
            company_start = row

    shift_start = body_start_row
    current_company = companies[body_start_row]
    current_shift = shifts[body_start_row]
    for row in range(body_start_row + 1, max_row + 2):
        company = companies[row] if row <= max_row else None
        shift = shifts[row] if row <= max_row else None
        if company != current_company or shift != current_shift:
            shift_end = row - 1
            if shift_start < shift_end:
                ws.merge_cells(
                    start_row=shift_start,
                    start_column=col_ca,
                    end_row=shift_end,
                    end_column=col_ca,
                )
            set_center(ws, shift_start, col_ca)
            current_company = company
            current_shift = shift
            shift_start = row

    dish_start = body_start_row
    current_company = companies[body_start_row]
    current_shift = shifts[body_start_row]
    current_quantity = quantities[body_start_row]
    current_dish = dishes[body_start_row]
    for row in range(body_start_row + 1, max_row + 2):
        company = companies[row] if row <= max_row else None
        shift = shifts[row] if row <= max_row else None
        quantity = quantities[row] if row <= max_row else None
        dish = dishes[row] if row <= max_row else None
        if (
            company != current_company
            or shift != current_shift
            or quantity != current_quantity
            or dish != current_dish
        ):
            dish_end = row - 1
            if dish_start < dish_end:
                ws.merge_cells(
                    start_row=dish_start,
                    start_column=col_so_luong,
                    end_row=dish_end,
                    end_column=col_so_luong,
                )
                ws.merge_cells(
                    start_row=dish_start,
                    start_column=col_ten_mon,
                    end_row=dish_end,
                    end_column=col_ten_mon,
                )
            ws.cell(dish_start, col_so_luong).alignment = Alignment(
                horizontal="center", vertical="center"
            )
            ws.cell(dish_start, col_ten_mon).alignment = Alignment(vertical="center")
            current_company = company
            current_shift = shift
            current_quantity = quantity
            current_dish = dish
            dish_start = row


def visible_last_column(ws, max_col):
    for col in range(max_col, 0, -1):
        value = ws.cell(header_row, col).value
        if isinstance(value, str) and value.strip().casefold() == "sourceid":
            continue
        return col
    return max_col


def apply_print_layout(ws, max_row, max_col, title_text):
    last_visible_col = visible_last_column(ws, max_col)
    first_visible_letter = get_column_letter(col_ma_kh)
    last_visible_letter = get_column_letter(last_visible_col)

    ws.merge_cells(
        start_row=title_row,
        start_column=col_ma_kh,
        end_row=title_row,
        end_column=last_visible_col,
    )
    title_cell = ws.cell(title_row, col_ma_kh)
    title_cell.value = title_text
    title_cell.font = Font(name="Arial", bold=True, size=title_font_size, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor="404040")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[title_row].height = 20

    # Ẩn các cột phụ; giữ H/I vì cần đối chiếu định mức khi đi chợ.
    for column_letter in hidden_print_columns:
        ws.column_dimensions[column_letter].hidden = True

    for letter, width in visible_column_widths.items():
        ws.column_dimensions[letter].width = width

    thin = Side(style="thin", color="B7B7B7")
    medium = Side(style="medium", color="808080")
    header_fill = PatternFill("solid", fgColor="D9D9D9")
    group_fill = PatternFill("solid", fgColor="EFEFEF")

    for col in range(col_ma_kh, last_visible_col + 1):
        cell = ws.cell(header_row, col)
        cell.font = Font(name="Arial", bold=True, size=header_font_size, color="000000")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin, right=thin, top=medium, bottom=medium)
    ws.row_dimensions[header_row].height = 22

    previous_group_key = None
    for row in range(body_start_row, max_row + 1):
        group_key = (
            ws.cell(row, col_ma_kh).value,
            ws.cell(row, col_ca).value,
            ws.cell(row, col_so_luong).value,
            ws.cell(row, col_ten_mon).value,
        )
        is_group_start = group_key != previous_group_key
        previous_group_key = group_key

        for col in range(col_ma_kh, last_visible_col + 1):
            cell = ws.cell(row, col)
            updated_font = copy(cell.font)
            updated_font.name = "Arial"
            updated_font.size = body_font_size
            cell.font = updated_font
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(
                left=thin,
                right=thin,
                top=medium if is_group_start else thin,
                bottom=thin,
            )
            if is_group_start and col in (
                col_ma_kh,
                col_ca,
                col_so_luong,
                col_ten_mon,
            ):
                cell.fill = group_fill

        ws.row_dimensions[row].height = 12

    for row in range(body_start_row, max_row + 1):
        for col in (col_ma_kh, col_ca):
            ws.cell(row, col).alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
        ws.cell(row, col_ten_mon).alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True
        )

    for row in range(body_start_row, max_row + 1):
        ws.cell(row, col_so_luong).number_format = "#,##0"
        ws.cell(row, col_khoi_luong).number_format = "#,##0.###"
        ws.cell(row, col_khoi_luong_di_cho).number_format = "#,##0.###"
        ws.cell(row, col_so_luong).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        for col in (col_khoi_luong, col_khoi_luong_di_cho):
            ws.cell(row, col).alignment = Alignment(
                horizontal="right", vertical="top", wrap_text=True
            )

    ws.freeze_panes = "C3"
    ws.sheet_view.showGridLines = False
    ws.auto_filter.ref = f"{first_visible_letter}{header_row}:{last_visible_letter}{max_row}"
    ws.print_area = f"{first_visible_letter}{title_row}:{last_visible_letter}{max_row}"
    ws.print_title_rows = None

    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.blackAndWhite = True
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = 0.2
    ws.page_margins.right = 0.2
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25
    ws.page_margins.header = 0.15
    ws.page_margins.footer = 0.15
    ws.oddHeader.center.text = ""
    ws.oddFooter.center.text = ""


def process_sheet(ws, file_path):
    max_row = ws.max_row
    if max_row < source_start_row:
        return
    max_col = ws.max_column

    date_text = collect_date_text(ws, source_start_row, max_row)
    kitchen_name = kitchen_name_from_file(file_path)
    title_text = f"Bếp: {kitchen_name}"
    if date_text:
        title_text = f"{title_text} | Ngày: {date_text}"

    unmerge_group_columns(ws, source_start_row)
    sort_rows_by_groups(ws, max_row, max_col)

    ws.insert_rows(title_row)
    max_row = ws.max_row

    merge_group_columns(ws, max_row)
    apply_print_layout(ws, max_row, max_col, title_text)


def save_workbook(wb, output_file):
    try:
        wb.save(output_file)
        return output_file
    except PermissionError:
        for index in range(1, 100):
            suffix = "mới" if index == 1 else f"mới {index}"
            fallback_file = output_file.with_name(
                f"{output_file.stem} - {suffix}{output_file.suffix}"
            )
            if not fallback_file.exists():
                wb.save(fallback_file)
                return fallback_file
        raise


def safe_filename(filename):
    filename = (filename or "file.xlsx").replace("\\", "/").split("/")[-1].strip()
    filename = filename.replace("\r", "").replace("\n", "")
    return filename or "file.xlsx"


def output_filename(filename):
    input_name = safe_filename(filename)
    suffix = Path(input_name).suffix.lower()
    if suffix not in {".xlsx", ".xlsm"}:
        suffix = ".xlsx"
    return f"{Path(input_name).stem} - da dinh dang{suffix}"


def content_disposition_filename(filename):
    filename = safe_filename(filename)
    ascii_fallback = filename.encode("ascii", "ignore").decode("ascii") or "bom.xlsx"
    ascii_fallback = ascii_fallback.replace('"', "")
    return f'attachment; filename="{ascii_fallback}"; filename*=UTF-8\'\'{quote(filename)}'


def format_workbook_bytes(file_bytes, filename):
    if not file_bytes:
        raise ValueError("File Excel đang trống.")

    safe_name = safe_filename(filename)
    if Path(safe_name).suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Vui lòng chọn file Excel .xlsx hoặc .xlsm.")

    workbook = load_workbook(BytesIO(file_bytes))
    worksheet = workbook.active
    process_sheet(worksheet, Path(safe_name))

    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def parse_uploaded_file(headers, body):
    content_type = headers.get("Content-Type", "")
    marker = "boundary="
    if marker not in content_type:
        raise ValueError("Form upload không hợp lệ.")

    boundary = content_type.split(marker, 1)[1].split(";", 1)[0].strip().strip('"')
    if not boundary:
        raise ValueError("Không đọc được boundary của file upload.")

    delimiter = b"--" + boundary.encode("utf-8")
    for raw_part in body.split(delimiter):
        part = raw_part.strip()
        if not part or part == b"--":
            continue
        if part.endswith(b"--"):
            part = part[:-2].strip()
        if b"\r\n\r\n" not in part:
            continue

        raw_headers, file_data = part.split(b"\r\n\r\n", 1)
        header_text = raw_headers.decode("utf-8", "replace")
        disposition_line = next(
            (
                line
                for line in header_text.splitlines()
                if line.lower().startswith("content-disposition:")
            ),
            "",
        )
        disposition_params = {}
        for segment in disposition_line.split(";")[1:]:
            if "=" not in segment:
                continue
            key, value = segment.split("=", 1)
            disposition_params[key.strip().lower()] = value.strip().strip('"')

        if disposition_params.get("name") != "excel_file":
            continue

        filename = "file.xlsx"
        if "filename*" in disposition_params:
            encoded_filename = disposition_params["filename*"]
            if "''" in encoded_filename:
                encoded_filename = encoded_filename.split("''", 1)[1]
            filename = unquote(encoded_filename)
        elif "filename" in disposition_params:
            filename = disposition_params["filename"]

        if file_data.endswith(b"\r\n"):
            file_data = file_data[:-2]
        return safe_filename(filename), file_data

    raise ValueError("Không tìm thấy file Excel trong form upload.")


index_html = """<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Định dạng BOM đi chợ</title>
  <style>
    :root {
      --bg: #f4f6f8;
      --panel: #ffffff;
      --text: #17202a;
      --muted: #5b6673;
      --line: #d8dee6;
      --accent: #145c52;
      --accent-strong: #0d4039;
      --soft: #e8f3f0;
      --danger: #9f2d2d;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      font-family: Arial, Helvetica, sans-serif;
      color: var(--text);
      background:
        linear-gradient(180deg, #ffffff 0, var(--bg) 260px),
        var(--bg);
    }
    main {
      width: min(920px, calc(100% - 32px));
      margin: 0 auto;
      padding: 40px 0;
    }
    .top {
      display: flex;
      align-items: flex-end;
      justify-content: space-between;
      gap: 20px;
      margin-bottom: 22px;
    }
    h1 {
      margin: 0;
      font-size: 30px;
      line-height: 1.2;
      letter-spacing: 0;
    }
    .badge {
      border: 1px solid var(--line);
      background: var(--panel);
      color: var(--muted);
      padding: 9px 12px;
      border-radius: 6px;
      font-size: 14px;
      white-space: nowrap;
    }
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: 0 16px 36px rgba(31, 42, 55, 0.08);
      overflow: hidden;
    }
    .form {
      padding: 26px;
      display: grid;
      gap: 20px;
    }
    .drop {
      display: grid;
      place-items: center;
      min-height: 260px;
      border: 2px dashed #aab5c2;
      border-radius: 8px;
      background: #fbfcfd;
      cursor: pointer;
      transition: border-color .18s ease, background .18s ease;
    }
    .drop:hover, .drop.is-dragover {
      border-color: var(--accent);
      background: var(--soft);
    }
    .drop input {
      position: absolute;
      opacity: 0;
      pointer-events: none;
    }
    .drop-inner {
      display: grid;
      justify-items: center;
      gap: 12px;
      text-align: center;
      padding: 22px;
    }
    .icon {
      width: 58px;
      height: 58px;
      border-radius: 8px;
      display: grid;
      place-items: center;
      background: var(--soft);
      color: var(--accent);
    }
    .icon svg {
      width: 30px;
      height: 30px;
    }
    .file-title {
      font-size: 20px;
      font-weight: 700;
    }
    .file-subtitle {
      color: var(--muted);
      font-size: 15px;
    }
    .actions {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      flex-wrap: wrap;
    }
    .status {
      min-height: 24px;
      color: var(--muted);
      font-size: 15px;
    }
    .status.error {
      color: var(--danger);
      font-weight: 700;
    }
    button {
      min-width: 190px;
      border: 0;
      border-radius: 6px;
      background: var(--accent);
      color: #ffffff;
      padding: 14px 20px;
      font-size: 16px;
      font-weight: 700;
      cursor: pointer;
    }
    button:hover { background: var(--accent-strong); }
    button:disabled {
      background: #9aa7b2;
      cursor: not-allowed;
    }
    .steps {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      border-top: 1px solid var(--line);
      background: #f9fafb;
    }
    .step {
      padding: 18px 20px;
      border-right: 1px solid var(--line);
      color: var(--muted);
      font-size: 14px;
    }
    .step:last-child { border-right: 0; }
    .step strong {
      display: block;
      color: var(--text);
      font-size: 15px;
      margin-bottom: 4px;
    }
    @media (max-width: 720px) {
      main { width: min(100% - 20px, 920px); padding: 24px 0; }
      .top { align-items: flex-start; flex-direction: column; }
      h1 { font-size: 25px; }
      .drop { min-height: 220px; }
      .actions { align-items: stretch; flex-direction: column; }
      button { width: 100%; }
      .steps { grid-template-columns: 1fr; }
      .step { border-right: 0; border-bottom: 1px solid var(--line); }
      .step:last-child { border-bottom: 0; }
    }
  </style>
</head>
<body>
  <main>
    <div class="top">
      <h1>Định dạng BOM đi chợ</h1>
      <div class="badge">A4 dọc · 1 trang · in đen trắng</div>
    </div>
    <section class="panel">
      <form class="form" action="/format" method="post" enctype="multipart/form-data">
        <label class="drop" id="drop">
          <input id="file" name="excel_file" type="file" accept=".xlsx,.xlsm" required>
          <span class="drop-inner">
            <span class="icon" aria-hidden="true">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
                <path d="M14 2v6h6"></path>
                <path d="M12 18v-6"></path>
                <path d="m9 15 3 3 3-3"></path>
              </svg>
            </span>
            <span class="file-title" id="fileTitle">Chọn file Excel</span>
            <span class="file-subtitle">Kéo thả file vào đây hoặc bấm để chọn</span>
          </span>
        </label>
        <div class="actions">
          <div class="status" id="status">Chưa chọn file</div>
          <button id="submit" type="submit" disabled>Xuất file đã định dạng</button>
        </div>
      </form>
      <div class="steps">
        <div class="step"><strong>1. Chọn file</strong>File BOM Excel cần in.</div>
        <div class="step"><strong>2. Xuất file</strong>Tool tự gom nhóm và căn 1 trang.</div>
        <div class="step"><strong>3. In A4</strong>Mở file tải về rồi in dọc.</div>
      </div>
    </section>
  </main>
  <script>
    const drop = document.getElementById('drop');
    const file = document.getElementById('file');
    const title = document.getElementById('fileTitle');
    const status = document.getElementById('status');
    const submit = document.getElementById('submit');
    const form = document.querySelector('form');

    function updateFileName() {
      const selected = file.files && file.files[0];
      title.textContent = selected ? selected.name : 'Chọn file Excel';
      status.textContent = selected ? 'Sẵn sàng xuất file' : 'Chưa chọn file';
      status.classList.remove('error');
      submit.disabled = !selected;
    }

    file.addEventListener('change', updateFileName);
    drop.addEventListener('dragover', event => {
      event.preventDefault();
      drop.classList.add('is-dragover');
    });
    drop.addEventListener('dragleave', () => drop.classList.remove('is-dragover'));
    drop.addEventListener('drop', event => {
      event.preventDefault();
      drop.classList.remove('is-dragover');
      if (event.dataTransfer.files.length) {
        file.files = event.dataTransfer.files;
        updateFileName();
      }
    });
    form.addEventListener('submit', () => {
      submit.disabled = true;
      status.textContent = 'Đang xử lý file...';
      window.setTimeout(() => {
        submit.disabled = false;
        status.textContent = file.files[0] ? 'Có thể xuất lại file' : 'Chưa chọn file';
      }, 1800);
    });
  </script>
</body>
</html>
"""


def error_html(message):
    escaped_message = html.escape(message)
    return f"""<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Không xử lý được file</title>
  <style>
    body {{
      margin: 0;
      min-height: 100vh;
      display: grid;
      place-items: center;
      font-family: Arial, Helvetica, sans-serif;
      background: #f4f6f8;
      color: #17202a;
    }}
    .box {{
      width: min(560px, calc(100% - 32px));
      background: #fff;
      border: 1px solid #d8dee6;
      border-radius: 8px;
      padding: 26px;
      box-shadow: 0 16px 36px rgba(31, 42, 55, 0.08);
    }}
    h1 {{ margin: 0 0 12px; font-size: 24px; }}
    p {{ margin: 0 0 18px; color: #5b6673; line-height: 1.5; }}
    a {{
      display: inline-block;
      background: #145c52;
      color: #fff;
      text-decoration: none;
      border-radius: 6px;
      padding: 12px 16px;
      font-weight: 700;
    }}
  </style>
</head>
<body>
  <div class="box">
    <h1>Không xử lý được file</h1>
    <p>{escaped_message}</p>
    <a href="/">Quay lại</a>
  </div>
</body>
</html>"""


class BomFormatterHandler(BaseHTTPRequestHandler):
    server_version = "BomFormatter/1.0"

    def send_text(self, status, content, content_type="text/html; charset=utf-8"):
        payload = content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(payload)

    def do_GET(self):
        if self.path in {"/", "/index.html"}:
            self.send_text(200, index_html)
            return
        if self.path == "/health":
            self.send_text(200, "OK", "text/plain; charset=utf-8")
            return
        self.send_text(404, error_html("Không tìm thấy trang."))

    def do_POST(self):
        if self.path != "/format":
            self.send_text(404, error_html("Không tìm thấy trang."))
            return

        try:
            content_length = int(self.headers.get("Content-Length", "0"))
            if content_length <= 0:
                raise ValueError("Vui lòng chọn file Excel trước khi xuất.")
            if content_length > max_upload_bytes:
                raise ValueError("File quá lớn. Giới hạn hiện tại là 50 MB.")

            body = self.rfile.read(content_length)
            filename, file_bytes = parse_uploaded_file(self.headers, body)
            output_bytes = format_workbook_bytes(file_bytes, filename)
            download_name = output_filename(filename)

            self.send_response(200)
            self.send_header(
                "Content-Type",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            self.send_header(
                "Content-Disposition", content_disposition_filename(download_name)
            )
            self.send_header("Content-Length", str(len(output_bytes)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(output_bytes)
        except Exception as exc:
            self.send_text(400, error_html(str(exc)))

    def log_message(self, format, *args):
        print(f"{self.address_string()} - {format % args}")


def run_web_server(host="127.0.0.1", port=8000, open_browser=True):
    last_error = None
    for candidate_port in range(port, port + 20):
        try:
            server = ThreadingHTTPServer((host, candidate_port), BomFormatterHandler)
            break
        except OSError as exc:
            last_error = exc
    else:
        raise RuntimeError(f"Không mở được cổng web: {last_error}")

    url = f"http://{host}:{server.server_port}"
    browser_url = f"http://127.0.0.1:{server.server_port}" if host == "0.0.0.0" else url
    print(f"Web đã sẵn sàng: {url}")
    print("Nhấn Ctrl+C để dừng.")
    if open_browser:
        webbrowser.open(browser_url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nĐã dừng web.")
    finally:
        server.server_close()


def run_batch():
    output_dir.mkdir(parents=True, exist_ok=True)

    files = sorted(input_dir.glob("*.xlsx"))
    files += sorted(input_dir.glob("*.xlsm"))
    files = [f for f in files if not f.name.startswith("~$")]

    if not files:
        print(f"Không tìm thấy file Excel trong thư mục: {input_dir}")
        return

    for file_path in files:
        wb = load_workbook(file_path)
        ws = wb.active  # nếu cần có thể đổi sang xử lý tất cả sheet
        process_sheet(ws, file_path)

        output_file = output_dir / file_path.name  # giữ nguyên tên file
        saved_file = save_workbook(wb, output_file)
        if saved_file == output_file:
            print(f"Đã gộp xong: {saved_file}")
        else:
            print(f"File đích đang mở, đã lưu bản mới: {saved_file}")


def main():
    parser = argparse.ArgumentParser(description="Định dạng file BOM Excel để in đi chợ.")
    parser.add_argument(
        "--batch",
        action="store_true",
        help="Xử lý tất cả file trong thư mục Excel và lưu vào thư mục Đã gộp.",
    )
    parser.add_argument("--host", default="127.0.0.1", help="Địa chỉ web local.")
    parser.add_argument("--port", type=int, default=8000, help="Cổng web local.")
    parser.add_argument(
        "--no-browser",
        action="store_true",
        help="Không tự mở trình duyệt sau khi bật web.",
    )
    args = parser.parse_args()

    if args.batch:
        run_batch()
    else:
        run_web_server(args.host, args.port, open_browser=not args.no_browser)


if __name__ == "__main__":
    main()
