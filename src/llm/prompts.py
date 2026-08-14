from __future__ import annotations

import json
import re
from typing import Any


def chunk_text(text: str, chunk_size: int = 3500, overlap: int = 300) -> list[str]:
    if len(text) <= chunk_size:
        return [text]
    chunks = []
    start = 0
    while start < len(text):
        end = start + chunk_size
        chunks.append(text[start:end])
        start += chunk_size - overlap
    return chunks


def merge_extracted_dict(base: dict[str, Any], new_data: dict[str, Any]) -> dict[str, Any]:
    for key, val in new_data.items():
        if val is None or val == "":
            continue
        if isinstance(val, dict):
            base_nested = base.setdefault(key, {})
            if isinstance(base_nested, dict):
                for sub_k, sub_v in val.items():
                    if sub_v is not None and sub_v != "" and base_nested.get(sub_k) is None:
                        base_nested[sub_k] = sub_v
        else:
            if base.get(key) is None or base.get(key) == "":
                base[key] = val
    return base


def build_extraction_prompt(text: str, source_file: str) -> str:
    schema = {
        "ngay_phat_hanh": "DD/MM/YYYY hoặc null",
        "so_quyet_dinh": "string hoặc null",
        "quyet_dinh_trich_yeu": "Toàn bộ câu 'Về việc...' (trích yếu), DỪNG LẠI trước chữ 'GIÁM ĐỐC' hoặc 'Căn cứ', KHÔNG lấy chữ 'QUYẾT ĐỊNH'",
        "so_hieu_giay": "Mã số phát hành GCN (ví dụ: 'BP 108090', 'CV 060750', 'C 782180') hoặc null",
        "so_vao_so": "Mã số vào sổ cấp GCN (ví dụ: 'CH 02339', 'CT 07395', '00180 QSDĐ/ND-NH') hoặc null",
        "chu_su_dung_1": "Tên đầy đủ của cá nhân/hộ gia đình/tổ chức được cấp GCN bị hủy (ví dụ: 'Nguyễn Thị Lang', 'Ngô Văn Điếp', 'Lê Đặng') hoặc null",
        "chu_su_dung_2": "Tên chủ cũ trước khi chỉnh lý/sang tên (nếu có) hoặc null",
        "cmnd_chu": "Số CMND/CCCD của chủ sử dụng 1 hoặc null",
        "muc_dich_su_dung_1": {
            "so_thua": "chỉ lấy số (ví dụ: '467', '179'), KHÔNG lấy tên ấp/kênh/xã hoặc null",
            "so_to": "chỉ lấy số (ví dụ: '16', '17') hoặc null",
            "dien_tich": "chuỗi diện tích đầy đủ kèm đơn vị (ví dụ: '1502 m²') hoặc null",
            "muc_dich": "mục đích sử dụng đất (ví dụ: 'Đất chuyên trồng lúa nước', 'Đất ở tại đô thị') hoặc null",
        },
        "muc_dich_su_dung_2": {
            "so_thua": "string hoặc null",
            "so_to": "string hoặc null",
            "dien_tich": "string hoặc null",
            "muc_dich": "string hoặc null",
        },
        "dia_chi": "Địa chỉ vị trí thửa đất (ví dụ: 'Ấp 2, xã Phước Tân Hưng, huyện Châu Thành, tỉnh Long An') hoặc null",
        "tinh": "Tên tỉnh/thành phố trực thuộc TW (ví dụ: 'Long An', 'Bình Thuận', 'Khánh Hòa', 'Bình Định') hoặc null",
        "ly_do": "Lý do hủy GCN (ví dụ: 'Giấy chứng nhận... bị mất', 'Ông Ngô Văn Điếp không giao nộp Giấy chứng nhận...') hoặc null",
        "nguon_goc_su_dung": "Hình thức cấp/giao đất (ví dụ: 'Nhà nước giao đất', 'Công nhận QSDĐ như giao đất không thu tiền sử dụng đất'). KHÔNG lấy căn cứ pháp lý hoặc null",
        "tinh_trang": "Đã hủy hoặc null",
        "ngay_hieu_luc": "DD/MM/YYYY hoặc null",
        "link": "string hoặc null",
    }
    return (
        "Bạn là chuyên viên trích xuất dữ liệu từ quyết định hành chính hủy GCN đất.\n"
        "Trả về DUY NHẤT một JSON object hợp lệ, không markdown, không giải thích.\n\n"
        "QUY TẮC BẮT BUỘC KHI TRÍCH XUẤT:\n"
        "1) chu_su_dung_1: Đọc kỹ câu trích yếu và Điều 1 để lấy tên cá nhân/tổ chức được cấp GCN bị hủy (tìm cụm 'đã cấp cho ông/bà...', 'cấp cho hộ ông/bà...', 'đã cấp ông/bà...').\n"
        "2) quyet_dinh_trich_yeu: Lấy trọn vẹn câu 'Về việc hủy Giấy chứng nhận...'. DỪNG LẠI trước tiêu đề 'GIÁM ĐỐC SỞ' hoặc các dòng 'Căn cứ...'. KHÔNG dính chữ 'QUYẾT ĐỊNH'.\n"
        "3) so_vao_so: Trích xuất số vào sổ cấp GCN (ví dụ: 'CH 02339', 'CT 07395', '00180 QSDĐ/ND-NH').\n"
        "4) dia_chi: Lấy vị trí thửa đất tại Điều 1 (đoạn 'Vị trí thửa đất:' hoặc vị trí tại xã/huyện), KHÔNG lấy địa chỉ thường trú.\n"
        "5) ly_do: Trích xuất nguyên văn lý do hủy GCN (tìm đoạn 'Lý do hủy:' hoặc lý do hủy ở Điều 1).\n"
        "6) so_thua & so_to: CHỈ LẤY SỐ (ví dụ: '467', '16'). Tuyệt đối không chứa tên địa danh/ấp/xã/kênh.\n"
        "7) tinh_trang: Trả về 'Đã hủy'.\n\n"
        f"FILE: {source_file}\n"
        f"SCHEMA: {json.dumps(schema, ensure_ascii=False)}\n\n"
        f"NỘI DUNG VĂN BẢN:\n{text}"
    )


def parse_llm_json(content: str) -> dict[str, Any]:
    text = content.strip()
    fence = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", text)
    if fence:
        text = fence.group(1).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        # Tự động sửa lỗi JSON bị ngắt ngoặc hoặc dư phẩy từ LLM
        text_clean = re.sub(r",(?=\s*[\}\]])", "", text)
        # Nếu thiếu ngoặc đóng JSON
        open_braces = text_clean.count("{") - text_clean.count("}")
        if open_braces > 0:
            if text_clean.rstrip().endswith('"'):
                text_clean += "}" * open_braces
            else:
                text_clean += '"' + "}" * open_braces
        try:
            return json.loads(text_clean)
        except Exception:
            # Fallback regex bóc tách các trường từ JSON dở dang
            extracted = {}
            for k in ["quyet_dinh_trich_yeu", "so_hieu_giay", "so_vao_so", "chu_su_dung_1", "cmnd_chu", "dia_chi", "tinh", "ly_do", "nguon_goc_su_dung"]:
                m = re.search(rf'"{k}"\s*:\s*"([^"]+)"', text)
                if m:
                    extracted[k] = m.group(1)
            return extracted
