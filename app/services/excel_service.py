import copy
import io
import re
from collections import OrderedDict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from app.schemas import DraftQuoteItem, ExcelSheetInfo, QuoteSummaryNumbers
from app.services.matcher_service import normalize_text

TUAN_ANH_TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "templates" / "tuan_anh_template.xlsx"

THIN_SIDE = Side(style="thin", color="CBD5E1")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
HEADER_FILL = PatternFill("solid", fgColor="0F172A")
SUBHEADER_FILL = PatternFill("solid", fgColor="F1F5F9")
TOTAL_FILL = PatternFill("solid", fgColor="ECFDF5")

INVALID_SHEET_CHARS = re.compile(r"[:\\/?*\[\]]")


def sanitize_sheet_title(name: str, existing: set[str] | None = None) -> str:
    """Chuẩn hóa tên sheet hợp lệ cho Excel (tối đa 31 ký tự, không chứa ký tự cấm, không trùng)."""
    cleaned = INVALID_SHEET_CHARS.sub(" ", (name or "Sheet1").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip("'") or "Sheet1"
    base = cleaned[:31]
    if existing is None or base not in existing:
        return base
    idx = 2
    while True:
        suffix = f" ({idx})"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        if candidate not in existing:
            return candidate
        idx += 1


def inspect_xlsx_sheets(file_bytes: bytes) -> list[ExcelSheetInfo]:
    """Đọc danh sách tất cả các sheet trong file Excel nhiều sheet."""
    wb = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    result: list[ExcelSheetInfo] = []
    for name in wb.sheetnames:
        ws = wb[name]
        headers: list[str] = []
        row_count = 0
        col_count = 0
        for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
            if any(v is not None and str(v).strip() != "" for v in row):
                row_count += 1
                col_count = max(col_count, len(row))
                if not headers and r_idx < 10:
                    headers = [str(v).strip() for v in row if v is not None and str(v).strip()][:8]
        result.append(
            ExcelSheetInfo(
                name=name,
                row_count=row_count,
                col_count=col_count,
                preview_headers=headers,
            )
        )
    wb.close()
    return result


def build_catalog_template_xlsx() -> bytes:
    """Tạo file Excel mẫu nhiều sheet (Thiết bị đóng cắt + Vỏ tủ & Phụ kiện) cho kho bảng kê giá."""
    wb = Workbook()

    sheets_seed = [
        (
            "ThietBiDongCat",
            [
                ["SCH-MCCB-3P100", "MCCB 3P 100A 25kA", "3P 100A 25kA", "Schneider", "Thiết bị đóng cắt", "Cái", 1450000, "cb khoi 100a, aptomat 3p 100a"],
                ["SCH-MCB-2P32", "MCB 2P 32A 6kA", "2P 32A 6kA", "Schneider", "Thiết bị đóng cắt", "Cái", 235000, "cb tep 2p 32a, at 2p 32a"],
                ["SCH-MCB-1P16", "MCB 1P 16A 6kA", "1P 16A 6kA", "Schneider", "Thiết bị đóng cắt", "Cái", 95000, "cb 1p 16a, at 1p 16a"],
            ],
        ),
        (
            "DieuKhien_VoTu",
            [
                ["SCH-KDT-32A", "Contactor 3P 32A 220V", "3P 32A 220V", "Schneider", "Điều khiển", "Cái", 680000, "khoi dong tu 32a, kdt 32a"],
                ["VN-VT-800600", "Vỏ tủ điện 800x600x250", "800x600x250 dày 1.5mm", "Việt Nam", "Vỏ tủ & Phụ kiện", "Vỏ", 1850000, "vo tu 800x600, tu dien 800x600"],
            ],
        ),
    ]

    headers = ["Mã hàng", "Tên thiết bị", "Thông số kỹ thuật", "Hãng", "Danh mục", "ĐVT", "Đơn giá", "Từ khóa viết tắt"]
    widths = [18, 28, 24, 14, 20, 10, 16, 30]

    for s_idx, (sheet_name, sample_rows) in enumerate(sheets_seed):
        ws = wb.active if s_idx == 0 else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER_ALL

        for row_data in sample_rows:
            ws.append(row_data)

        for row_idx in range(2, ws.max_row + 1):
            for col_idx in range(1, len(headers) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.border = BORDER_ALL
                c.font = Font(name="Calibri", size=11)
                if col_idx == 7:
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")

        for idx, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = width
        ws.row_dimensions[1].height = 26

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


COLUMN_ALIASES = {
    "code": {"ma hang", "ma vat tu", "ma sp", "code", "sku", "ma"},
    "name": {"ten thiet bi", "ten vat tu", "ten hang", "ten san pham", "name", "hang hoa", "mo ta"},
    "spec": {"thong so", "thong so ky thuat", "quy cach", "spec", "specification"},
    "brand": {"hang", "hang sx", "thuong hieu", "nha san xuat", "brand"},
    "category": {"danh muc", "nhom hang", "loai", "category"},
    "unit": {"dvt", "don vi", "don vi tinh", "unit"},
    "unit_price": {"don gia", "gia", "gia ban", "price", "unit price"},
    "aliases": {"tu khoa", "tu khoa viet tat", "alias", "aliases", "ghi chu"},
}


def _parse_single_catalog_sheet(ws: Worksheet, sheet_title: str) -> list[dict[str, Any]]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header_row_idx = 0
    col_map: dict[str, int] = {}
    for idx, row in enumerate(rows[:10]):
        candidate_map: dict[str, int] = {}
        for col_i, cell_val in enumerate(row):
            norm = normalize_text(str(cell_val or ""))
            for field, alias_set in COLUMN_ALIASES.items():
                if norm in alias_set and field not in candidate_map:
                    candidate_map[field] = col_i
        if "name" in candidate_map and "unit_price" in candidate_map:
            header_row_idx = idx
            col_map = candidate_map
            break

    if not col_map:
        col_map = {"code": 0, "name": 1, "spec": 2, "brand": 3, "category": 4, "unit": 5, "unit_price": 6, "aliases": 7}

    parsed_items: list[dict[str, Any]] = []
    sheet_prefix = re.sub(r"[^A-Za-z0-9]", "", normalize_text(sheet_title).upper())[:6] or "SH"

    for row_num, row in enumerate(rows[header_row_idx + 1 :], start=1):
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue

        def _val(field: str, default: str = "") -> str:
            idx = col_map.get(field)
            if idx is None or idx >= len(row) or row[idx] is None:
                return default
            return str(row[idx]).strip()

        name = _val("name")
        if not name:
            continue

        code = _val("code") or f"{sheet_prefix}-{row_num:04d}"
        price_raw = _val("unit_price", "0").replace(",", "").replace(" ", "")
        try:
            unit_price = float(price_raw)
        except ValueError:
            unit_price = 0.0

        parsed_items.append(
            {
                "code": code,
                "name": name,
                "spec": _val("spec"),
                "brand": _val("brand"),
                "category": _val("category") or sheet_title or "Thiết bị chung",
                "unit": _val("unit") or "Cái",
                "unit_price": max(unit_price, 0.0),
                "aliases": _val("aliases"),
            }
        )

    return parsed_items


def parse_catalog_xlsx(file_bytes: bytes, sheet_names: list[str] | None = None) -> tuple[list[dict[str, Any]], list[str]]:
    """Đọc 1, nhiều hoặc toàn bộ các sheet trong file Excel bảng kê giá."""
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    target_names = (
        [name for name in sheet_names if name in wb.sheetnames]
        if sheet_names
        else list(wb.sheetnames)
    )
    if not target_names:
        target_names = [wb.sheetnames[0]]

    all_items: list[dict[str, Any]] = []
    processed_sheets: list[str] = []
    for s_name in target_names:
        ws = wb[s_name]
        rows = _parse_single_catalog_sheet(ws, s_name)
        if rows:
            all_items.extend(rows)
            processed_sheets.append(s_name)
    return all_items, processed_sheets


def _write_quote_detail_sheet(
    ws: Worksheet,
    quote_code: str,
    title: str,
    sheet_subtitle: str,
    customer_name: str,
    customer_contact: str,
    notes: str,
    items: list[DraftQuoteItem],
    discount_percent: float,
    vat_percent: float,
) -> dict[str, int]:
    """Ghi 1 sheet báo giá chi tiết và trả về số dòng của các ô tổng để liên kết xuyên sheet."""
    ws.merge_cells("A1:I1")
    heading = f"{title.upper()} — {sheet_subtitle.upper()}" if sheet_subtitle else title.upper()
    ws["A1"] = heading or "BẢNG BÁO GIÁ THIẾT BỊ"
    ws["A1"].font = Font(name="Calibri", size=15, bold=True, color="0F172A")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws["A2"] = "Mã báo giá:"
    ws["B2"] = quote_code
    ws["F2"] = "Ngày lập:"
    ws["G2"] = datetime.now().strftime("%d/%m/%Y")

    ws["A3"] = "Khách hàng:"
    ws["B3"] = customer_name or "Quý Khách hàng"
    ws["F3"] = "Liên hệ:"
    ws["G3"] = customer_contact or "-"

    for row_i in (2, 3):
        ws.cell(row=row_i, column=1).font = Font(name="Calibri", size=10, bold=True, color="334155")
        ws.cell(row=row_i, column=6).font = Font(name="Calibri", size=10, bold=True, color="334155")

    header_row = 5
    headers = ["STT", "Mã vật tư", "Tên thiết bị / Vật tư", "Thông số kỹ thuật", "Hãng", "ĐVT", "SL", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=header)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_ALL
    ws.row_dimensions[header_row].height = 28

    start_data_row = header_row + 1
    for idx, item in enumerate(items, start=1):
        r = start_data_row + idx - 1
        ws.cell(row=r, column=1, value=idx).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=2, value=item.item_code or "-")
        ws.cell(row=r, column=3, value=item.name)
        ws.cell(row=r, column=4, value=item.spec)
        ws.cell(row=r, column=5, value=item.brand)
        ws.cell(row=r, column=6, value=item.unit).alignment = Alignment(horizontal="center", vertical="center")

        c_qty = ws.cell(row=r, column=7, value=item.quantity)
        c_qty.number_format = "#,##0.##"
        c_qty.alignment = Alignment(horizontal="right", vertical="center")

        c_price = ws.cell(row=r, column=8, value=item.unit_price)
        c_price.number_format = "#,##0"
        c_price.alignment = Alignment(horizontal="right", vertical="center")

        c_total = ws.cell(row=r, column=9, value=f"=G{r}*H{r}")
        c_total.number_format = "#,##0"
        c_total.alignment = Alignment(horizontal="right", vertical="center")

        for col_i in range(1, 10):
            cell = ws.cell(row=r, column=col_i)
            cell.font = Font(name="Calibri", size=11)
            cell.border = BORDER_ALL
        ws.row_dimensions[r].height = 22

    end_data_row = start_data_row + max(len(items) - 1, 0)
    sum_row = end_data_row + 1

    ws.merge_cells(start_row=sum_row, start_column=1, end_row=sum_row, end_column=8)
    ws.cell(row=sum_row, column=1, value="Cộng tiền hàng").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=sum_row, column=1).font = Font(name="Calibri", size=11, bold=True)
    ws.cell(row=sum_row, column=9, value=f"=SUM(I{start_data_row}:I{end_data_row})" if items else 0)
    ws.cell(row=sum_row, column=9).number_format = "#,##0"
    ws.cell(row=sum_row, column=9).font = Font(name="Calibri", size=11, bold=True)

    disc_row = sum_row + 1
    ws.merge_cells(start_row=disc_row, start_column=1, end_row=disc_row, end_column=8)
    ws.cell(row=disc_row, column=1, value=f"Chiết khấu ({discount_percent:g}%)").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=disc_row, column=9, value=f"=ROUND(I{sum_row}*{discount_percent}/100,0)")
    ws.cell(row=disc_row, column=9).number_format = "#,##0"

    vat_row = disc_row + 1
    ws.merge_cells(start_row=vat_row, start_column=1, end_row=vat_row, end_column=8)
    ws.cell(row=vat_row, column=1, value=f"Thuế GTGT / VAT ({vat_percent:g}%)").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=vat_row, column=9, value=f"=ROUND((I{sum_row}-I{disc_row})*{vat_percent}/100,0)")
    ws.cell(row=vat_row, column=9).number_format = "#,##0"

    grand_row = vat_row + 1
    ws.merge_cells(start_row=grand_row, start_column=1, end_row=grand_row, end_column=8)
    ws.cell(row=grand_row, column=1, value="TỔNG CỘNG THANH TOÁN (VNĐ)").alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=grand_row, column=1).font = Font(name="Calibri", size=12, bold=True, color="065F46")
    ws.cell(row=grand_row, column=9, value=f"=I{sum_row}-I{disc_row}+I{vat_row}")
    ws.cell(row=grand_row, column=9).number_format = "#,##0"
    ws.cell(row=grand_row, column=9).font = Font(name="Calibri", size=12, bold=True, color="065F46")

    for r in (sum_row, disc_row, vat_row, grand_row):
        ws.row_dimensions[r].height = 24
        for col_i in range(1, 10):
            cell = ws.cell(row=r, column=col_i)
            cell.border = BORDER_ALL
            if r == grand_row:
                cell.fill = TOTAL_FILL
            elif r == sum_row:
                cell.fill = SUBHEADER_FILL

    if notes:
        note_row = grand_row + 2
        ws.cell(row=note_row, column=1, value="Ghi chú:").font = Font(name="Calibri", size=10, bold=True)
        ws.merge_cells(start_row=note_row, start_column=2, end_row=note_row, end_column=9)
        ws.cell(row=note_row, column=2, value=notes).font = Font(name="Calibri", size=10, italic=True)

    widths = [7, 16, 30, 22, 14, 9, 10, 18, 20]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    return {"sum_row": sum_row, "disc_row": disc_row, "vat_row": vat_row, "grand_row": grand_row}


def _copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst.font = copy.copy(src.font)
        dst.fill = copy.copy(src.fill)
        dst.border = copy.copy(src.border)
        dst.alignment = copy.copy(src.alignment)
        dst.number_format = src.number_format


def _populate_tuan_anh_sheet(
    ws: Worksheet,
    quote_code: str,
    title: str,
    customer_name: str,
    customer_contact: str,
    items: list[DraftQuoteItem],
    vat_percent: float,
) -> dict[str, int]:
    """Điền dữ liệu báo giá vào đúng mẫu Công ty Cơ điện Tuấn Anh (giữ nguyên logo, MST, điều khoản thanh toán)."""
    ws["B8"] = (title or "BÁO GIÁ SẢN PHẨM").upper()
    ws["B10"] = f"Khách hàng : {customer_name or ''}".rstrip()
    ws["B14"] = f"Tel: {customer_contact or ''}".rstrip()
    ws["D10"] = f"Ngày báo giá: {datetime.now().strftime('%d/%m/%Y')} ({quote_code})"

    start_row = 19
    template_item_rows = 3  # R19..R21 trong file mẫu
    target_rows = max(len(items), 1)
    delta = target_rows - template_item_rows

    # Lưu và bỏ merge cho các dòng từ R22 trở xuống trước khi thêm/bớt dòng
    lower_merges: list[tuple[int, int, int, int]] = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= 22:
            lower_merges.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
            ws.unmerge_cells(str(rng))

    # Lưu style mẫu của dòng 19
    sample_styles = [ws.cell(row=start_row, column=c) for c in range(2, 9)]
    sample_height = ws.row_dimensions[start_row].height or 24

    if delta > 0:
        ws.insert_rows(22, amount=delta)
    elif delta < 0:
        ws.delete_rows(19 + target_rows, amount=-delta)

    # Khôi phục merge các dòng tổng kết & điều khoản ở vị trí mới
    for r1, c1, r2, c2 in lower_merges:
        ws.merge_cells(start_row=r1 + delta, start_column=c1, end_row=r2 + delta, end_column=c2)

    # Ghi từng dòng vật tư
    for idx, item in enumerate(items, start=1):
        r = start_row + idx - 1
        ws.row_dimensions[r].height = max(sample_height, 24)
        for col_offset, src_cell in enumerate(sample_styles):
            _copy_cell_style(src_cell, ws.cell(row=r, column=2 + col_offset))

        desc = item.name if not item.spec or item.spec.lower() in item.name.lower() else f"{item.name} ({item.spec})"
        ws.cell(row=r, column=2, value=idx).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r, column=3, value=desc).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(row=r, column=4, value=item.unit or "Cái").alignment = Alignment(horizontal="center", vertical="center")

        c_qty = ws.cell(row=r, column=5, value=item.quantity)
        c_qty.number_format = "#,##0.##"
        c_qty.alignment = Alignment(horizontal="right", vertical="center")

        c_price = ws.cell(row=r, column=6, value=item.unit_price)
        c_price.number_format = "#,##0"
        c_price.alignment = Alignment(horizontal="right", vertical="center")

        c_total = ws.cell(row=r, column=7, value=f"=E{r}*F{r}")
        c_total.number_format = "#,##0"
        c_total.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=r, column=8, value=item.note or "").alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    end_row = start_row + target_rows - 1
    sum_row = end_row + 1
    vat8_row = sum_row + 1
    vat10_row = sum_row + 2
    grand_row = sum_row + 3

    ws.cell(row=sum_row, column=7, value=f"=SUM(G{start_row}:G{end_row})" if items else 0).number_format = "#,##0"

    rows_8: list[str] = []
    rows_10: list[str] = []
    for idx, item in enumerate(items, start=1):
        r = start_row + idx - 1
        rate = item.vat_rate if item.vat_rate is not None else vat_percent
        if abs(rate - 8.0) < 0.01:
            rows_8.append(f"G{r}")
        elif rate > 0:
            rows_10.append(f"G{r}")

    def _sum_expr(cells: list[str]) -> str:
        if not cells:
            return ""
        if len(cells) == len(items):
            return f"G{sum_row}"
        if len(cells) <= 12:
            return "+".join(cells) if len(cells) == 1 else f"({'+'.join(cells)})"
        return f"SUM({','.join(cells)})"

    expr8 = _sum_expr(rows_8)
    expr10 = _sum_expr(rows_10)
    tax10_mult = 0.1 if (vat_percent in (0, 8, 10)) else (vat_percent / 100.0)

    ws.cell(row=vat8_row, column=7, value=f"=ROUND({expr8}*0.08,0)" if expr8 else 0).number_format = "#,##0"
    ws.cell(row=vat10_row, column=7, value=f"=ROUND({expr10}*{tax10_mult:g},0)" if expr10 else 0).number_format = "#,##0"
    ws.cell(row=grand_row, column=7, value=f"=G{sum_row}+G{vat8_row}+G{vat10_row}").number_format = "#,##0"

    return {"sum_row": sum_row, "vat8_row": vat8_row, "vat10_row": vat10_row, "grand_row": grand_row}


def export_quote_to_xlsx(
    quote_code: str,
    title: str,
    customer_name: str,
    customer_contact: str,
    notes: str,
    items: list[DraftQuoteItem],
    summary: QuoteSummaryNumbers,
) -> bytes:
    """
    Xuất file Excel báo giá theo đúng mẫu Công ty Cơ điện Tuấn Anh (giữ logo, MST, điều khoản thanh toán).
    Hỗ trợ nhiều sheet và tự động tạo sheet TongHop công thức xuyên sheet khi có >= 2 sheet.
    """
    grouped: OrderedDict[str, list[DraftQuoteItem]] = OrderedDict()
    for item in items:
        s_name = (item.sheet_name or "Báo giá chính").strip() or "Báo giá chính"
        grouped.setdefault(s_name, []).append(item)

    if not grouped:
        grouped["Báo giá chính"] = []

    if TUAN_ANH_TEMPLATE_PATH.exists():
        wb = load_workbook(TUAN_ANH_TEMPLATE_PATH)
        for hidden_name in list(wb.sheetnames):
            if wb[hidden_name].sheet_state != "visible":
                del wb[hidden_name]
        wb.active = 0
        base_ws = wb.worksheets[0]
        used_titles: set[str] = set()

        if len(grouped) == 1:
            only_name, only_items = next(iter(grouped.items()))
            base_ws.title = sanitize_sheet_title(only_name, used_titles)
            _populate_tuan_anh_sheet(
                ws=base_ws,
                quote_code=quote_code,
                title=title,
                customer_name=customer_name,
                customer_contact=customer_contact,
                items=only_items,
                vat_percent=summary.vat_percent,
            )
        else:
            summary_ws = wb.create_sheet(title="TongHop", index=0)
            used_titles.add("TongHop")
            detail_refs: list[tuple[str, int, dict[str, int]]] = []

            for idx_s, (raw_sheet_name, sheet_items) in enumerate(grouped.items()):
                ws = base_ws if idx_s == 0 else wb.copy_worksheet(base_ws)
                safe_title = sanitize_sheet_title(raw_sheet_name, used_titles)
                used_titles.add(safe_title)
                ws.title = safe_title
                refs = _populate_tuan_anh_sheet(
                    ws=ws,
                    quote_code=quote_code,
                    title=f"{title} — {raw_sheet_name}",
                    customer_name=customer_name,
                    customer_contact=customer_contact,
                    items=sheet_items,
                    vat_percent=summary.vat_percent,
                )
                detail_refs.append((safe_title, len(sheet_items), refs))

            summary_ws.merge_cells("A1:F1")
            summary_ws["A1"] = f"TỔNG HỢP {title.upper()}"
            summary_ws["A1"].font = Font(name="Calibri", size=15, bold=True, color="0F172A")
            summary_ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
            summary_ws.row_dimensions[1].height = 28
            summary_ws["A2"] = f"Mã báo giá: {quote_code}"
            summary_ws["D2"] = f"Khách hàng: {customer_name or 'Quý Khách hàng'}"

            headers = ["STT", "Tên Sheet / Hạng mục", "Số dòng", "Trước thuế (VNĐ)", "Thuế GTGT (VNĐ)", "Sau thuế (VNĐ)"]
            for c_i, h in enumerate(headers, start=1):
                cell = summary_ws.cell(row=4, column=c_i, value=h)
                cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                cell.fill = HEADER_FILL
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = BORDER_ALL

            start_r = 5
            for idx, (sheet_title, count_items, refs) in enumerate(detail_refs, start=1):
                r = start_r + idx - 1
                q_sheet = f"'{sheet_title}'"
                summary_ws.cell(row=r, column=1, value=idx).alignment = Alignment(horizontal="center")
                summary_ws.cell(row=r, column=2, value=sheet_title)
                summary_ws.cell(row=r, column=3, value=count_items).alignment = Alignment(horizontal="right")
                summary_ws.cell(row=r, column=4, value=f"={q_sheet}!G{refs['sum_row']}").number_format = "#,##0"
                summary_ws.cell(row=r, column=5, value=f"={q_sheet}!G{refs['vat8_row']}+{q_sheet}!G{refs['vat10_row']}").number_format = "#,##0"
                summary_ws.cell(row=r, column=6, value=f"={q_sheet}!G{refs['grand_row']}").number_format = "#,##0"
                for c_i in range(1, 7):
                    summary_ws.cell(row=r, column=c_i).border = BORDER_ALL

            end_r = start_r + len(detail_refs) - 1
            tot_r = end_r + 1
            summary_ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=3)
            summary_ws.cell(row=tot_r, column=1, value="TỔNG CỘNG TOÀN BỘ CÁC SHEET").font = Font(name="Calibri", size=11, bold=True, color="065F46")
            for col_i, col_l in [(4, "D"), (5, "E"), (6, "F")]:
                c = summary_ws.cell(row=tot_r, column=col_i, value=f"=SUM({col_l}{start_r}:{col_l}{end_r})")
                c.number_format = "#,##0"
                c.font = Font(name="Calibri", size=11, bold=True, color="065F46")
            for col_i in range(1, 7):
                summary_ws.cell(row=tot_r, column=col_i).border = BORDER_ALL
                summary_ws.cell(row=tot_r, column=col_i).fill = TOTAL_FILL
            for col_i, w in enumerate([7, 30, 12, 20, 18, 22], start=1):
                summary_ws.column_dimensions[get_column_letter(col_i)].width = w

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    # Fallback nếu không có file mẫu
    wb = Workbook()
    used_titles = set()
    only_name, only_items = next(iter(grouped.items()))
    ws = wb.active
    ws.title = sanitize_sheet_title(only_name, used_titles)
    _write_quote_detail_sheet(
        ws=ws,
        quote_code=quote_code,
        title=title,
        sheet_subtitle="",
        customer_name=customer_name,
        customer_contact=customer_contact,
        notes=notes,
        items=only_items,
        discount_percent=summary.discount_percent,
        vat_percent=summary.vat_percent,
    )
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def fill_existing_workbook_xlsx(
    template_bytes: bytes,
    target_sheet: str,
    write_mode: str,
    quote_code: str,
    title: str,
    customer_name: str,
    customer_contact: str,
    notes: str,
    items: list[DraftQuoteItem],
    discount_percent: float,
    vat_percent: float,
) -> bytes:
    """
    Đổ dữ liệu đã bóc tách (từ ảnh chụp giấy tờ / sơ đồ / tin nhắn) vào ĐÚNG file Excel nhiều sheet có sẵn của khách,
    giữ nguyên toàn bộ các sheet khác trong file!
    - write_mode == 'new_sheet': tạo sheet mới trong file Excel đó.
    - write_mode == 'append_sheet': ghi nối tiếp dòng mới vào cuối sheet đã chọn.
    """
    wb = load_workbook(io.BytesIO(template_bytes))
    existing_names = set(wb.sheetnames)

    if write_mode == "append_sheet" and target_sheet in wb.sheetnames:
        ws = wb[target_sheet]
        # Tìm dòng cuối cùng có dữ liệu
        last_row = 0
        for r_idx in range(ws.max_row, 0, -1):
            row_vals = [ws.cell(row=r_idx, column=c).value for c in range(1, max(ws.max_column, 9) + 1)]
            if any(v is not None and str(v).strip() != "" for v in row_vals):
                last_row = r_idx
                break

        start_row = last_row + 1
        if last_row == 0:
            headers = ["STT", "Mã vật tư", "Tên thiết bị / Vật tư", "Thông số kỹ thuật", "Hãng", "ĐVT", "SL", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)"]
            for c_i, h in enumerate(headers, start=1):
                cell = ws.cell(row=1, column=c_i, value=h)
                cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                cell.fill = HEADER_FILL
                cell.border = BORDER_ALL
            start_row = 2

        for idx, item in enumerate(items, start=1):
            r = start_row + idx - 1
            ws.cell(row=r, column=1, value=idx)
            ws.cell(row=r, column=2, value=item.item_code or "-")
            ws.cell(row=r, column=3, value=item.name)
            ws.cell(row=r, column=4, value=item.spec)
            ws.cell(row=r, column=5, value=item.brand)
            ws.cell(row=r, column=6, value=item.unit)
            c_qty = ws.cell(row=r, column=7, value=item.quantity)
            c_qty.number_format = "#,##0.##"
            c_price = ws.cell(row=r, column=8, value=item.unit_price)
            c_price.number_format = "#,##0"
            c_tot = ws.cell(row=r, column=9, value=f"=G{r}*H{r}")
            c_tot.number_format = "#,##0"
            for c_i in range(1, 10):
                ws.cell(row=r, column=c_i).border = BORDER_ALL
    else:
        safe_name = sanitize_sheet_title(target_sheet or "NhapLieuAI", existing_names)
        ws = wb.create_sheet(title=safe_name)
        _write_quote_detail_sheet(
            ws=ws,
            quote_code=quote_code,
            title=title,
            sheet_subtitle=target_sheet,
            customer_name=customer_name,
            customer_contact=customer_contact,
            notes=notes,
            items=items,
            discount_percent=discount_percent,
            vat_percent=vat_percent,
        )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
