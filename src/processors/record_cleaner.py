from __future__ import annotations

import re
from typing import Any
from src.models import ExtractionRecord
from src.processors.file_renamer import generate_renamed_filename


def apply_llm_result(record: ExtractionRecord, data: dict[str, Any]) -> ExtractionRecord:
    md1 = data.get("muc_dich_su_dung_1") or {}
    md2 = data.get("muc_dich_su_dung_2") or {}

    record.ngay_phat_hanh = data.get("ngay_phat_hanh")
    record.so_quyet_dinh = data.get("so_quyet_dinh")
    record.quyet_dinh_trich_yeu = data.get("quyet_dinh_trich_yeu")
    record.so_hieu_giay = data.get("so_hieu_giay")
    record.so_vao_so = data.get("so_vao_so")
    record.chu_su_dung_1 = data.get("chu_su_dung_1")
    record.chu_su_dung_2 = data.get("chu_su_dung_2")
    record.cmnd_chu = data.get("cmnd_chu")
    record.so_thua_1 = str(md1.get("so_thua")) if md1.get("so_thua") is not None else None
    record.so_to_1 = str(md1.get("so_to")) if md1.get("so_to") is not None else None
    record.dien_tich_1 = str(md1.get("dien_tich")) if md1.get("dien_tich") is not None else None
    record.muc_dich_1 = str(md1.get("muc_dich")) if md1.get("muc_dich") is not None else None
    record.so_thua_2 = str(md2.get("so_thua")) if md2.get("so_thua") is not None else None
    record.so_to_2 = str(md2.get("so_to")) if md2.get("so_to") is not None else None
    record.dien_tich_2 = str(md2.get("dien_tich")) if md2.get("dien_tich") is not None else None
    record.muc_dich_2 = str(md2.get("muc_dich")) if md2.get("muc_dich") is not None else None
    record.dia_chi = data.get("dia_chi")
    record.tinh = data.get("tinh")
    record.ly_do = data.get("ly_do")
    record.nguon_goc_su_dung = data.get("nguon_goc_su_dung")
    record.tinh_trang = data.get("tinh_trang")
    record.ngay_hieu_luc = data.get("ngay_hieu_luc")
    record.link = data.get("link") or generate_renamed_filename(record)
    return record


def sanitize_and_fallback_record(record: ExtractionRecord) -> ExtractionRecord:
    clean_raw = re.sub(r"[\*\_\`]", "", record.raw_text or "")

    # 1. Sanitize & fallback so_quyet_dinh
    if record.so_quyet_dinh:
        val = record.so_quyet_dinh.strip()
        if re.search(r"ngày\s*tháng\s*năm", val, re.I) or re.search(r"ngày\s+\d{1,2}\s+tháng", val, re.I):
            record.so_quyet_dinh = None
        elif not re.search(r"\d+", val) and not re.search(r"/QĐ", val, re.I):
            record.so_quyet_dinh = None
        elif val.startswith("Số /") or val.startswith("Số: /"):
            record.so_quyet_dinh = None

    if not record.so_quyet_dinh and clean_raw:
        so_qd_match = re.search(r"Số\s*:?\s*(\d+[^\s/\n]*\s*/\s*[A-ZĐa-z0-9\-_]+)", clean_raw)
        if so_qd_match:
            record.so_quyet_dinh = so_qd_match.group(1).strip()

    if record.so_quyet_dinh:
        record.so_quyet_dinh = re.sub(r"\s*/\s*", "/", record.so_quyet_dinh)

    # 2. Sanitize & fallback so_hieu_giay
    if not record.so_hieu_giay and clean_raw:
        gcn_match = re.search(
            r"(?:số\s+phát\s+hành|số\s+phát\s+hành\s+GCN|giấy\s+chứng\s+nhận[^\.\n]*?số)\s+([A-Za-z]{1,2}\s*\d{5,7})\b",
            clean_raw,
            re.I,
        )
        if not gcn_match:
            gcn_match = re.search(r"\b([A-Za-z]{1,2}\s*\d{5,7})\b", clean_raw)
        if gcn_match:
            record.so_hieu_giay = gcn_match.group(1).strip()

    # 3. Fallback ngay_phat_hanh & cmnd_chu
    if not record.ngay_phat_hanh and clean_raw:
        ngay_match = re.search(r"ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})", clean_raw, re.I)
        if ngay_match:
            record.ngay_phat_hanh = f"{int(ngay_match.group(1)):02d}/{int(ngay_match.group(2)):02d}/{ngay_match.group(3)}"

    if not record.cmnd_chu and clean_raw:
        cmnd_match = re.search(r"(?:CMND\s+số|số\s+CMND|CCCD\s+số|số\s+CCCD|CMND|CCCD)\s*:?\s*(\d{9,12})\b", clean_raw, re.I)
        if cmnd_match:
            record.cmnd_chu = cmnd_match.group(1).strip()

    # 5. Sanitize & fallback so_thua, so_to, dien_tich, muc_dich from text/tables
    if record.so_thua_1 and re.search(r"(?:ấp|xã|huyện|kênh|đường|thôn|phường|tỉnh)", str(record.so_thua_1), re.I):
        record.so_thua_1 = None

    if not record.so_thua_1 and clean_raw:
        st_match = re.search(r"(?:thửa\s+đất\s+số|thửa\s+số|thửa)\s*(\d+)", clean_raw, re.I)
        if st_match:
            record.so_thua_1 = st_match.group(1).strip()

    if not record.so_to_1 and clean_raw:
        to_match = re.search(r"(?:tờ\s+bản\s+đồ\s+số|tờ\s+số|tờ\s+bản\s+đồ)\s*(\d+)", clean_raw, re.I)
        if to_match:
            record.so_to_1 = to_match.group(1).strip()

    # Fallback dien_tich_1 & muc_dich_1 from inline text if missing
    if not record.dien_tich_1 and clean_raw:
        dt_match = re.search(r"diện\s+tích\s*(?:là)?\s*:?\s*(\d+(?:[\,\.]\d+)?\s*m²?)", clean_raw, re.I)
        if dt_match:
            val_dt = dt_match.group(1).strip()
            if not val_dt.lower().endswith("m²") and not val_dt.lower().endswith("m2"):
                val_dt += " m²"
            record.dien_tich_1 = val_dt

    if not record.muc_dich_1 and clean_raw:
        dt_md = re.search(r"diện\s+tích\s*(?:là)?\s*:?\s*\d+(?:[\,\.]\d+)?\s*m²?\s+([^;\.\n]+?)(?:;|\.|\n|$)", clean_raw, re.I)
        if dt_md:
            md_val = dt_md.group(1).strip()
            md_val = re.sub(r",\s*thời\s+hạn.*$", "", md_val, flags=re.I).strip()
            md_val = re.sub(r",\s*nguồn\s+gốc.*$", "", md_val, flags=re.I).strip()
            if not md_val.startswith("|"):
                record.muc_dich_1 = md_val
        else:
            md_alone = re.search(r"mục\s+đích\s+(?:sử\s+dụng\s*)?:?\s*([^;\.\n]+?)(?:;|\.|\n|$)", clean_raw, re.I)
            if md_alone:
                md_val = md_alone.group(1).strip()
                if not md_val.startswith("|"):
                    md_val = re.sub(r",\s*thời\s+hạn.*$", "", md_val, flags=re.I).strip()
                    md_val = re.sub(r",\s*nguồn\s+gốc.*$", "", md_val, flags=re.I).strip()
                    record.muc_dich_1 = md_val

    # Table regex fallback if multiple land parcels exist in markdown table
    table_rows = re.findall(r"\|\s*(\d+)\s*\|\s*(\d+)\s*\|\s*(\d+(?:\,\d+)?)\s*\|\s*([A-Za-z0-9\s]+?)\s*\|", clean_raw)
    if table_rows:
        row1 = table_rows[0]
        if not record.so_to_1:
            record.so_to_1 = row1[0].strip()
        if not record.so_thua_1:
            record.so_thua_1 = row1[1].strip()
        if not record.dien_tich_1:
            record.dien_tich_1 = f"{row1[2].strip()} m²"
        if not record.muc_dich_1:
            record.muc_dich_1 = row1[3].strip()

        if len(table_rows) > 1:
            row2 = table_rows[1]
            if not record.so_to_2:
                record.so_to_2 = row2[0].strip()
            if not record.so_thua_2:
                record.so_thua_2 = row2[1].strip()
            if not record.dien_tich_2:
                record.dien_tich_2 = f"{row2[2].strip()} m²"
            if not record.muc_dich_2:
                record.muc_dich_2 = row2[3].strip()

    # 6. Sanitize nguon_goc_su_dung
    if record.nguon_goc_su_dung:
        ng = record.nguon_goc_su_dung
        if re.search(r"(?:Căn cứ|Đề nghị|Tờ trình|Công ty|Chi nhánh)", ng, re.I):
            record.nguon_goc_su_dung = None

    if not record.nguon_goc_su_dung and clean_raw:
        ng_match = re.search(r"(?:nguồn\s+gốc\s+sử\s+dụng|nguồn\s+gốc)\s*:?\s*([^;\.\n]+)", clean_raw, re.I)
        if ng_match:
            record.nguon_goc_su_dung = ng_match.group(1).strip()

    # 7. Rule-based tinh_trang
    if re.search(r"Hủy\s+Giấy\s+chứng\s+nhận", clean_raw, re.I) or re.search(r"Hủy\s+01\s+\(một\)\s+Giấy\s+chứng\s+nhận", clean_raw, re.I):
        record.tinh_trang = "Đã hủy"

    # 8. Clean quyet_dinh_trich_yeu
    if record.quyet_dinh_trich_yeu:
        ty = record.quyet_dinh_trich_yeu.strip()
        ty = re.sub(r"^(?:QUYẾT\s+ĐỊNH|QUYET\s+DINH)\s*:?\s*", "", ty, flags=re.I).strip()
        record.quyet_dinh_trich_yeu = ty

    # Re-generate link filename
    record.link = generate_renamed_filename(record)
    return record


def mark_review_if_incomplete(record: ExtractionRecord) -> ExtractionRecord:
    if not record.so_quyet_dinh:
        record.review_reasons.append("missing_so_quyet_dinh")
    if not record.ngay_phat_hanh:
        record.review_reasons.append("missing_ngay_phat_hanh")
    if not record.so_hieu_giay:
        record.review_reasons.append("missing_so_hieu_giay")
    if record.review_reasons:
        record.review_required = True
    return record
