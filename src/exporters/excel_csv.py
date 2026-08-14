from __future__ import annotations

import csv
import sys
from pathlib import Path
from typing import Any
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from src.models import ExtractionRecord


def build_excel_row(record: ExtractionRecord, stt: int) -> dict[str, Any]:
    return {
        "Số thứ tự": stt,
        "Ngày phát hành": record.ngay_phat_hanh,
        "Số quyết định": record.so_quyet_dinh,
        "Quyết định (về việc/trích yếu)": record.quyet_dinh_trich_yeu,
        "Số hiệu giấy": record.so_hieu_giay,
        "Số vào sổ": record.so_vao_so,
        "Chủ sử dụng 1": record.chu_su_dung_1,
        "Chủ sử dụng 2": record.chu_su_dung_2,
        "CMND chủ": record.cmnd_chu,
        "Mục đích sử dụng 1 - Số thửa": record.so_thua_1,
        "Mục đích sử dụng 1 - Số tờ": record.so_to_1,
        "Mục đích sử dụng 1 - Diện tích": record.dien_tich_1,
        "Mục đích sử dụng 1 - Mục đích": record.muc_dich_1,
        "Mục đích sử dụng 2 - Số thửa": record.so_thua_2,
        "Mục đích sử dụng 2 - Số tờ": record.so_to_2,
        "Mục đích sử dụng 2 - Diện tích": record.dien_tich_2,
        "Mục đích sử dụng 2 - Mục đích": record.muc_dich_2,
        "Địa chỉ": record.dia_chi,
        "Tỉnh": record.tinh,
        "Lý do": record.ly_do,
        "Nguồn gốc sử dụng": record.nguon_goc_su_dung,
        "Tình trạng": record.tinh_trang,
        "Ngày hiệu lực": record.ngay_hieu_luc,
        "LINK": record.link,
    }


def export_records_xlsx(records: list[ExtractionRecord], output_xlsx: Path) -> None:
    from openpyxl import load_workbook

    if not records:
        return

    valid_records = records
    sample_row = build_excel_row(valid_records[0], 1)
    headers = list(sample_row.keys())

    # Check if Excel file already exists from previous runs
    if output_xlsx.exists():
        try:
            wb = load_workbook(output_xlsx)
            ws = wb.active
            # Collect existing links / source files to avoid duplicate rows
            existing_links = set()
            for r_idx in range(2, ws.max_row + 1):
                val = ws.cell(row=r_idx, column=len(headers)).value  # LINK column is the last column
                if val:
                    existing_links.add(str(val).strip())

            start_stt = ws.max_row  # Header is row 1
            for r in valid_records:
                r_dict = build_excel_row(r, start_stt)
                link_val = str(r_dict.get("LINK") or "").strip()
                # Skip if record already present in Excel file
                if link_val and link_val in existing_links:
                    continue
                start_stt += 1
                r_dict["Số thứ tự"] = start_stt - 1
                ws.append([r_dict.get(h) for h in headers])
                if link_val:
                    existing_links.add(link_val)

        except Exception as exc:
            sys.stderr.write(f"[EXCEL] Không thể đọc file cũ ({exc}), tạo file Excel mới...\n")
            wb = Workbook()
            ws = wb.active
            ws.title = "ThongTinHuyGiay"
            ws.append(headers)
            ws.freeze_panes = "A2"
            for i, r in enumerate(valid_records, start=1):
                r_dict = build_excel_row(r, i)
                ws.append([r_dict.get(h) for h in headers])
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "ThongTinHuyGiay"
        ws.append(headers)
        ws.freeze_panes = "A2"
        for i, r in enumerate(valid_records, start=1):
            r_dict = build_excel_row(r, i)
            ws.append([r_dict.get(h) for h in headers])

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(str(header))
        for row_idx in range(2, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 60)

    try:
        wb.save(output_xlsx)
    except PermissionError:
        fallback = output_xlsx.parent / f"{output_xlsx.stem}_out.xlsx"
        sys.stderr.write(f"Cảnh báo: File '{output_xlsx}' đang được mở bởi ứng dụng khác. Đang lưu vào '{fallback}'...\n")
        wb.save(fallback)


def export_records_csv(records: list[ExtractionRecord], output_csv: Path) -> None:
    valid_records = [
        r for r in records
        if any([r.so_quyet_dinh, r.so_hieu_giay, r.chu_su_dung_1, r.quyet_dinh_trich_yeu, (r.raw_text or "").strip()])
    ]
    rows = [build_excel_row(r, i) for i, r in enumerate(valid_records, start=1)]
    if not rows:
        return
    headers = list(rows[0].keys())
    with output_csv.open("w", encoding="utf-8-sig", newline="") as fp:
        writer = csv.DictWriter(fp, fieldnames=headers)
        writer.writeheader()
        writer.writerows(rows)
