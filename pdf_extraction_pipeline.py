from __future__ import annotations

import os
os.environ["TORCH_COMPILE_DISABLE"] = "1"
os.environ["TORCHDYNAMO_DISABLE"] = "1"

import argparse
import csv
import json
import queue
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.utils import get_column_letter


DEFAULT_LLM_URL = os.getenv("LLM_URL", "https://openrouter.ai/api/v1")
DEFAULT_LLM_MODEL = os.getenv("LLM_MODEL", "inclusionai/ling-2.6-flash")

TOKENROUTER_BASE_URL = DEFAULT_LLM_URL
TOKENROUTER_MODEL = DEFAULT_LLM_MODEL


@dataclass
class LLMConfig:
    url: str = DEFAULT_LLM_URL
    model: str = DEFAULT_LLM_MODEL
    api_key: str = ""
    temperature: float = 0.0
    max_tokens: int = 2048
    timeout: int = 120


@dataclass
class ExtractionRecord:
    source_file: str
    raw_text: str
    pdf_type: str | None
    markdown: str | None
    so_quyet_dinh: str | None = None
    ngay_phat_hanh: str | None = None
    ngay_hieu_luc: str | None = None
    quyet_dinh_trich_yeu: str | None = None
    chu_su_dung_1: str | None = None
    chu_su_dung_2: str | None = None
    dia_chi: str | None = None
    review_required: bool = False
    review_reasons: list[str] = field(default_factory=list)
    so_hieu_giay: str | None = None
    so_vao_so: str | None = None
    cmnd_chu: str | None = None
    so_thua_1: str | None = None
    so_to_1: str | None = None
    dien_tich_1: str | None = None
    muc_dich_1: str | None = None
    so_thua_2: str | None = None
    so_to_2: str | None = None
    dien_tich_2: str | None = None
    muc_dich_2: str | None = None
    tinh: str | None = None
    ly_do: str | None = None
    nguon_goc_su_dung: str | None = None
    tinh_trang: str | None = None
    link: str | None = None


class PdfInspectorParser:
    def __init__(self) -> None:
        try:
            import pdf_inspector  # type: ignore
        except ImportError:
            alt_path = r"D:\Miniconda\envs\pdf-inspector\Lib\site-packages"
            if alt_path not in sys.path and os.path.exists(alt_path):
                sys.path.append(alt_path)
            try:
                import pdf_inspector  # type: ignore
            except ImportError as exc:  # pragma: no cover
                raise RuntimeError(
                    "Missing dependency 'pdf-inspector'. Install with: pip install pdf-inspector"
                ) from exc
        self._pdf_inspector = pdf_inspector

    def parse(self, pdf_path: Path) -> dict[str, Any]:
        result = self._pdf_inspector.process_pdf(str(pdf_path))
        pdf_type = getattr(result, "pdf_type", None) or getattr(result, "pdfType", None)
        markdown = getattr(result, "markdown", None)
        return {"pdf_type": pdf_type, "markdown": markdown, "text": markdown or ""}


class HeaderEasyOcrExtractor:
    """
    Phần 1: Trích xuất so_quyet_dinh và ngay_phat_hanh từ vùng Tiêu đề (Header).
    Tự động crop sát mép trên chữ 'QUYẾT ĐỊNH' trên Trang 1 và dùng EasyOCR VI + Fuzzy Regex.
    """

    def __init__(self) -> None:
        self._reader: Any = None

    def _get_reader(self) -> Any:
        if self._reader is None:
            try:
                import easyocr  # type: ignore
                self._reader = easyocr.Reader(["vi", "en"], gpu=False)
                sys.stderr.write("[DEBUG HeaderOCR] Khởi tạo EasyOCR VI ('vi', 'en') thành công.\n")
            except Exception as exc:  # pragma: no cover
                sys.stderr.write(f"[DEBUG HeaderOCR] Cảnh báo: Không thể khởi tạo EasyOCR: {exc}\n")
                return None
        return self._reader

    def extract_header(self, pdf_path: Path, output_debug_dir: Path | None = None) -> dict[str, str | None]:
        sys.stderr.write(f"[DEBUG HeaderOCR] --- Bắt đầu phần 1 (Header OCR) cho: {pdf_path.name} ---\n")
        try:
            try:
                import fitz
            except ImportError:
                import pymupdf as fitz

            doc = fitz.open(str(pdf_path))
            page = doc[0]
            page_rect = page.rect

            # Tìm vị trí từ khóa "QUYẾT ĐỊNH" trên trang 1
            qd_rects = page.search_for("QUYẾT ĐỊNH")
            if qd_rects:
                header_bottom = qd_rects[0].y0 - 5
                sys.stderr.write(f"[DEBUG HeaderOCR] Đã tìm thấy từ khóa 'QUYẾT ĐỊNH' tại Y={qd_rects[0].y0:.1f}pt. Crop sát trên.\n")
            else:
                header_bottom = page_rect.y0 + (page_rect.height * 0.16)
                sys.stderr.write(f"[DEBUG HeaderOCR] Không thấy từ khóa 'QUYẾT ĐỊNH'. Crop fallback 16% chiều cao (Y={header_bottom:.1f}pt).\n")

            header_rect = fitz.Rect(
                page_rect.x0 + 15,
                page_rect.y0 + 20,
                page_rect.x1 - 15,
                header_bottom
            )

            # Render ảnh crop PNG 300 DPI (zoom 4x)
            mat = fitz.Matrix(4.0, 4.0)
            pix = page.get_pixmap(matrix=mat, clip=header_rect)
            img_bytes = pix.tobytes("png")

            # Lưu ảnh crop debug nếu có chỉ định output_debug_dir
            if output_debug_dir:
                crop_debug_dir = output_debug_dir / "header_crops"
                crop_debug_dir.mkdir(parents=True, exist_ok=True)
                crop_file = crop_debug_dir / f"{pdf_path.stem}_header_crop.png"
                pix.save(str(crop_file))
                sys.stderr.write(f"[DEBUG HeaderOCR] Đã lưu ảnh Crop xem trước: {crop_file}\n")

            doc.close()

            reader = self._get_reader()
            if not reader:
                return {"so_quyet_dinh": None, "ngay_phat_hanh": None, "tinh": None}

            results = reader.readtext(img_bytes, detail=0)
            raw_text = " ".join(results)
            sys.stderr.write(f"[DEBUG HeaderOCR] Raw EasyOCR VI text: \"{raw_text}\"\n")

            return self._normalize_and_extract(raw_text)
        except Exception as exc:
            sys.stderr.write(f"[DEBUG HeaderOCR] Lỗi khi xử lý Header OCR {pdf_path.name}: {exc}\n")
            return {"so_quyet_dinh": None, "ngay_phat_hanh": None, "tinh": None}

    def _normalize_and_extract(self, raw_text: str) -> dict[str, str | None]:
        text = raw_text
        # Chuẩn hóa các lỗi đọc chệch ký tự phổ biến của EasyOCR
        text = re.sub(r"Số\s*:?\s*(\d+)\s*(?:/|I|l|1)?\s*(?:Q4|IQĐ|IQD|QĐ|QD)", r"Số: \1/QĐ", text, flags=re.I)
        text = re.sub(r"/(?:Q4|IQĐ|IQD|QĐ|QD)", "/QĐ", text, flags=re.I)
        text = re.sub(r"\bIQĐ\b", "QĐ", text, flags=re.I)
        text = re.sub(r"ngày\s*(\d{1,2})", r"ngày \1", text, flags=re.I)
        text = re.sub(r"tháng\s*(?:Ol|0l|O1|o1)\s*năm", "tháng 01 năm", text, flags=re.I)

        # 1. Trích xuất so_quyet_dinh
        so_qd = None
        so_match = re.search(r"Số\s*:?\s*(\d+[^\s/\n]*\s*/\s*[A-ZĐa-z0-9\-_]+)", text, re.I)
        if not so_match:
            so_match = re.search(r"(\d{2,5}\s*/\s*[A-ZĐa-z0-9\-_]+)", text)
        if so_match:
            so_qd = re.sub(r"\s*/\s*", "/", so_match.group(1).strip())

        # 2. Trích xuất ngay_phat_hanh
        ngay_phat_hanh = None
        ngay_match = re.search(r"ngày\s*(\d{1,2})\s*tháng\s*(\d{1,2})\s*năm\s*(\d{4})", text, re.I)
        if ngay_match:
            day = int(ngay_match.group(1))
            month = int(ngay_match.group(2))
            year = ngay_match.group(3)
            ngay_phat_hanh = f"{day:02d}/{month:02d}/{year}"

        # 3. Trích xuất tinh
        tinh = None
        tinh_match = re.search(r"(Khánh\s+Hòa|Bình\s+Định|Long\s+An|Bình\s+Thuận|Quảng\s+Nam)", text, re.I)
        if tinh_match:
            tinh = tinh_match.group(1).strip()

        sys.stderr.write(f"[DEBUG HeaderOCR] KẾT QUẢ PHẦN 1 -> Số QĐ: {so_qd} | Ngày: {ngay_phat_hanh} | Tỉnh: {tinh}\n")
        return {
            "so_quyet_dinh": so_qd,
            "ngay_phat_hanh": ngay_phat_hanh,
            "tinh": tinh
        }

    def extract_full_page_ocr(self, pdf_path: Path, max_pages: int = 2) -> str:
        sys.stderr.write(f"[DEBUG FallbackOCR] --- Đang quét EasyOCR toàn trang cho PDF scanned: {pdf_path.name} ---\n")
        try:
            try:
                import fitz
            except ImportError:
                import pymupdf as fitz

            doc = fitz.open(str(pdf_path))
            reader = self._get_reader()
            if not reader:
                return ""

            page_texts = []
            num_pages = min(len(doc), max_pages)
            for page_idx in range(num_pages):
                page = doc[page_idx]
                mat = fitz.Matrix(2.0, 2.0)
                pix = page.get_pixmap(matrix=mat)
                img_bytes = pix.tobytes("png")
                results = reader.readtext(img_bytes, detail=0)
                page_texts.append(" ".join(results))
            doc.close()
            full_text = "\n\n".join(page_texts)
            sys.stderr.write(f"[DEBUG FallbackOCR] Đã trích xuất thành công {len(full_text)} ký tự bằng EasyOCR VI.\n")
            return full_text
        except Exception as exc:
            sys.stderr.write(f"[DEBUG FallbackOCR] Lỗi EasyOCR full page: {exc}\n")
            return ""


class LLMExtractor:
    """Gọi LLM API (TokenRouter / OpenRouter / OpenAI) bằng OpenAI SDK."""

    def __init__(self, config: LLMConfig | None = None) -> None:
        from openai import OpenAI

        self.config = config or LLMConfig()
        api_key = self.config.api_key or load_tokenrouter_api_key()
        self.client = OpenAI(
            base_url=self.config.url or TOKENROUTER_BASE_URL,
            api_key=api_key,
            timeout=30.0,
        )

    def extract(self, text: str, source_file: str) -> dict[str, Any]:
        prompt = build_extraction_prompt(text, source_file)
        content = self._call_tokenrouter(prompt, source_file)
        return parse_llm_json(content)

    def extract_with_queue(self, text: str, source_file: str) -> dict[str, Any]:
        chunks = chunk_text(text, chunk_size=3500, overlap=300)
        sys.stderr.write(f"[DEBUG BodyLLM] --- Bắt đầu phần 2 (Body LLM) cho: {source_file} (Tổng {len(chunks)} phần) ---\n")
        if len(chunks) == 1:
            return self.extract(chunks[0], source_file)

        task_q: queue.Queue[tuple[int, str]] = queue.Queue()
        for idx, chk in enumerate(chunks, start=1):
            task_q.put((idx, chk))

        merged_data: dict[str, Any] = {}
        required_fields = ["quyet_dinh_trich_yeu", "chu_su_dung_1", "dia_chi", "ly_do"]

        while not task_q.empty():
            idx, chunk_text_part = task_q.get()
            part_name = f"{source_file} (phần {idx}/{len(chunks)})"
            sys.stderr.write(f"[DEBUG BodyLLM] Đang gửi LLM API phần {idx}/{len(chunks)}...\n")
            try:
                data = self.extract(chunk_text_part, part_name)
                merged_data = merge_extracted_dict(merged_data, data)
            except Exception as exc:
                sys.stderr.write(f"[DEBUG BodyLLM] Lỗi khi xử lý {part_name}: {exc}\n")

            if all(merged_data.get(k) is not None for k in required_fields):
                sys.stderr.write(f"[DEBUG BodyLLM] Đã thu thập đủ các trường bắt buộc tại phần {idx}/{len(chunks)}. Dừng sớm.\n")
                break

        return merged_data

    def _call_tokenrouter(self, prompt: str, source_name: str = "") -> str:
        messages = [
            {
                "role": "system",
                "content": (
                    "Bạn là chuyên viên trích xuất dữ liệu quyết định hành chính Việt Nam. "
                    "Chỉ trả về JSON hợp lệ, không markdown, không giải thích."
                ),
            },
            {"role": "user", "content": prompt},
        ]

        import time
        max_retries = 5
        last_error = None

        for attempt in range(1, max_retries + 1):
            try:
                t0 = time.time()
                response = self.client.chat.completions.create(
                    model=self.config.model,
                    messages=messages,
                    stream=False,
                    temperature=self.config.temperature,
                    max_tokens=self.config.max_tokens,
                )
                elapsed = round(time.time() - t0, 2)
                content = response.choices[0].message.content or ""
                sys.stderr.write(f"[DEBUG LLM API] Nhận phản hồi {self.config.model} thành công ({elapsed}s).\n")
                return content
            except Exception as exc:
                last_error = exc
                err_str = str(exc).lower()
                sys.stderr.write(f"[DEBUG LLM API] Cảnh báo lỗi {self.config.model} (lần {attempt}/{max_retries}): {exc}\n")
                if attempt < max_retries:
                    if "429" in err_str or "request limit" in err_str or "too many requests" in err_str:
                        sys.stderr.write("[DEBUG LLM API] Chạm giới hạn Rate Limit (5 req/phút). Đang tự động nghỉ 13s...\n")
                        time.sleep(13)
                    else:
                        time.sleep(3 * attempt)

        raise RuntimeError(f"Gọi LLM {self.config.model} thất bại sau {max_retries} lần thử: {last_error}")


def load_tokenrouter_api_key() -> str:
    key = os.getenv("OPENROUTER_API_KEY") or os.getenv("TOKENROUTER_API_KEY") or os.getenv("OPENAI_API_KEY")
    if key:
        return key.strip().strip('"').strip("'")

    env_path = Path(__file__).resolve().parent / ".env"
    if env_path.exists():
        for line in env_path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            name, value = line.split("=", 1)
            name = name.strip().lower()
            value = value.strip().strip('"').strip("'")
            if name in {"api_key", "openrouter_api_key", "tokenrouter_api_key", "openai_api_key"} and value:
                return value
    raise RuntimeError("Thiếu API key (.env hoặc OPENROUTER_API_KEY / TOKENROUTER_API_KEY).")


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
            # Thêm ngoặc kép và ngoặc nhọn đóng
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


def generate_renamed_filename(record: ExtractionRecord) -> str:
    so_qd = record.so_quyet_dinh or "KhongSo"
    so_qd_clean = _sanitize_filename_part(so_qd)

    tinh = record.tinh or "KTT"
    tinh_clean = _sanitize_filename_part(tinh)

    ngay = record.ngay_phat_hanh or record.ngay_hieu_luc or "KhongNgay"
    ngay_clean = _sanitize_filename_part(ngay.replace("/", "-"))

    return f"{so_qd_clean}_{tinh_clean}_{ngay_clean}.pdf"


def _sanitize_filename_part(value: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "-", value).strip()
    cleaned = re.sub(r"\s+", "-", cleaned)
    cleaned = re.sub(r"-{2,}", "-", cleaned).strip("-._ ")
    return cleaned or "NA"


def rename_pdf_by_link(
    source_pdf: str | Path,
    link_name: str | None,
    *,
    output_dir: str | Path | None = None,
    copy: bool = False,
) -> Path:
    import shutil

    src = Path(source_pdf)
    if not src.exists():
        raise FileNotFoundError(f"Không tìm thấy file nguồn: {src}")
    if not src.is_file():
        raise ValueError(f"Không phải file: {src}")

    if not link_name or not str(link_name).strip():
        raise ValueError("LINK trống — không thể đổi tên file.")

    target_name = Path(str(link_name).strip()).name
    if not target_name.lower().endswith(".pdf"):
        target_name = f"{target_name}.pdf"
    target_name = _sanitize_filename_part(target_name[:-4]) + ".pdf"

    dest_dir = Path(output_dir) if output_dir else src.parent
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / target_name

    if dest.resolve() == src.resolve():
        return dest

    if dest.exists():
        stem = dest.stem
        suffix = dest.suffix
        idx = 1
        while True:
            candidate = dest_dir / f"{stem}_{idx}{suffix}"
            if not candidate.exists():
                dest = candidate
                break
            idx += 1

    if copy:
        shutil.copy2(src, dest)
    else:
        src.rename(dest)
    return dest


def rename_record_source_pdf(
    record: ExtractionRecord,
    source_pdf: str | Path,
    *,
    output_dir: str | Path | None = None,
    copy: bool = False,
) -> Path:
    link_name = record.link or generate_renamed_filename(record)
    record.link = link_name if str(link_name).lower().endswith(".pdf") else f"{link_name}.pdf"
    new_path = rename_pdf_by_link(
        source_pdf,
        record.link,
        output_dir=output_dir,
        copy=copy,
    )
    record.source_file = new_path.name
    record.link = new_path.name
    return new_path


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


def process_pdf_file(
    parser: PdfInspectorParser,
    pdf_path: Path,
    llm: LLMExtractor,
    *,
    header_ocr: HeaderEasyOcrExtractor | None = None,
    output_debug_dir: str | Path | None = None,
    rename_file: bool = False,
    rename_output_dir: str | Path | None = None,
    copy_on_rename: bool = False,
) -> ExtractionRecord:
    debug_dir = Path(output_debug_dir) if output_debug_dir else None

    # PHẦN 1: Trích xuất So_QĐ & Ngay_Phat_Hanh bằng EasyOCR VI từ vùng Header crop
    header_info = {}
    if header_ocr:
        header_info = header_ocr.extract_header(pdf_path, output_debug_dir=debug_dir)

    # PHẦN 2: Trích xuất toàn bộ dữ liệu Body từ pdf_inspector + LLM TokenRouter
    parsed = parser.parse(pdf_path)
    record = ExtractionRecord(
        source_file=pdf_path.name,
        raw_text=parsed["text"],
        pdf_type=str(parsed["pdf_type"]) if parsed["pdf_type"] is not None else None,
        markdown=parsed["markdown"],
    )

    pdf_type = (record.pdf_type or "").lower()
    if pdf_type not in {"text_based", "mixed"}:
        sys.stderr.write(f"[DEBUG Pipeline] Bỏ qua file '{pdf_path.name}' vì không phải PDF dạng text (pdf_type: {pdf_type}).\n")
        record.review_required = True
        record.review_reasons.append("non_text_pdf")
        return record

    if not record.raw_text.strip():
        sys.stderr.write(f"[DEBUG Pipeline] Bỏ qua file '{pdf_path.name}' vì nội dung text rỗng.\n")
        record.review_required = True
        record.review_reasons.append("empty_text")
        return record

    extract_fn = getattr(llm, "extract_with_queue", llm.extract)
    data = extract_fn(record.raw_text, record.source_file)
    record = apply_llm_result(record, data)

    # Gộp kết quả Phần 1 (Header OCR) vào record nếu tìm thấy
    if header_info.get("so_quyet_dinh"):
        sys.stderr.write(f"[DEBUG Pipeline] Ưu tiên lấy so_quyet_dinh từ Header OCR: {header_info['so_quyet_dinh']}\n")
        record.so_quyet_dinh = header_info["so_quyet_dinh"]
    if header_info.get("ngay_phat_hanh"):
        sys.stderr.write(f"[DEBUG Pipeline] Ưu tiên lấy ngay_phat_hanh từ Header OCR: {header_info['ngay_phat_hanh']}\n")
        record.ngay_phat_hanh = header_info["ngay_phat_hanh"]
    if header_info.get("tinh") and not record.tinh:
        record.tinh = header_info["tinh"]

    record = sanitize_and_fallback_record(record)
    record = mark_review_if_incomplete(record)

    if rename_output_dir or (rename_file and record.link):
        try:
            if rename_file and record.link:
                rename_record_source_pdf(
                    record,
                    pdf_path,
                    output_dir=rename_output_dir,
                    copy=copy_on_rename,
                )
            elif rename_output_dir:
                dest_dir = Path(rename_output_dir)
                dest_dir.mkdir(parents=True, exist_ok=True)
                dest_path = dest_dir / pdf_path.name
                if dest_path.resolve() != pdf_path.resolve():
                    if copy_on_rename:
                        shutil.copy2(pdf_path, dest_path)
                    else:
                        pdf_path.rename(dest_path)
                    record.source_file = dest_path.name
        except Exception as exc:
            record.review_required = True
            record.review_reasons.append(f"move_failed:{exc}")

    return record


def run_pipeline(
    input_folder: Path,
    llm: LLMExtractor,
    limit: int | None = None,
    *,
    output_debug_dir: str | Path | None = None,
    output_xlsx: str | Path | None = None,
    rename_file: bool = False,
    rename_output_dir: str | Path | None = None,
    copy_on_rename: bool = False,
) -> tuple[list[ExtractionRecord], dict[str, Any]]:
    import gc
    parser = PdfInspectorParser()
    header_ocr = HeaderEasyOcrExtractor()
    if input_folder.is_file():
        files = [input_folder]
    else:
        all_files = sorted([f for f in input_folder.glob("*.pdf") if not f.name.startswith("~$")])
        if limit and limit > 0:
            files = all_files[:limit]
        else:
            files = all_files

    total_count = len(files)
    sys.stderr.write(f"\n[PIPELINE] Bắt đầu xử lý {total_count} file PDF...\n")

    records: list[ExtractionRecord] = []
    errors: list[dict[str, str]] = []

    for idx, pdf_path in enumerate(files, start=1):
        pct = round((idx / total_count) * 100, 1) if total_count else 100
        sys.stderr.write(f"\n[TIẾN TRÌNH {idx}/{total_count} ({pct}%)] Đang xử lý: {pdf_path.name}\n")
        try:
            record = process_pdf_file(
                parser,
                pdf_path,
                llm,
                header_ocr=header_ocr,
                output_debug_dir=output_debug_dir,
                rename_file=rename_file,
                rename_output_dir=rename_output_dir,
                copy_on_rename=copy_on_rename,
            )
            records.append(record)
        except Exception as exc:
            sys.stderr.write(f"[LỖI XỬ LÝ FILE] {pdf_path.name}: {exc}\n")
            errors.append({"file": pdf_path.name, "error": str(exc)})

        # Tự động lưu định kỳ vào Excel mỗi 5 file để đảm bảo không mất dữ liệu nếu bị ngắt giữa chừng
        if output_xlsx and len(records) > 0 and (len(records) % 5 == 0 or idx == total_count):
            try:
                export_records_xlsx(records, Path(output_xlsx))
                sys.stderr.write(f"[AUTO-SAVE] Đã tự động lưu {len(records)} bản ghi vào Excel: {output_xlsx}\n")
            except Exception as save_exc:
                sys.stderr.write(f"[CẢNH BÁO AUTO-SAVE] Không thể lưu Excel tự động: {save_exc}\n")

        # Thu dọn bộ nhớ RAM định kỳ
        gc.collect()

    summary = {
        "total_files": len(files),
        "processed_ok": len(records),
        "errors": errors,
        "review_required_count": sum(1 for r in records if r.review_required),
        "records": [
            {
                "source_file": r.source_file,
                "pdf_type": r.pdf_type,
                "so_quyet_dinh": r.so_quyet_dinh,
                "ngay_phat_hanh": r.ngay_phat_hanh,
                "link": r.link,
                "review_required": r.review_required,
                "review_reasons": r.review_reasons,
                "raw_text": r.raw_text,
            }
            for r in records
        ],
        "excel_rows": [build_excel_row(r, i) for i, r in enumerate(records, start=1)],
    }
    return records, summary


def main() -> None:
    if sys.platform == "win32":
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass

    cli = argparse.ArgumentParser(
        description="PDF -> EasyOCR Header + pdf-inspector Body -> TokenRouter DeepSeek / OpenRouter -> Excel"
    )
    cli.add_argument("--input-folder", required=True)
    cli.add_argument("--limit", type=int, default=0, help="Số lượng file cần xử lý (Mặc định 0: Chạy toàn bộ)")
    cli.add_argument("--output-json", default="")
    cli.add_argument("--output-csv", default="")
    cli.add_argument("--output-xlsx", default="")
    cli.add_argument("--output-debug-dir", default="", help="Thư mục lưu văn bản raw (.md) và ảnh crop header để debug")
    cli.add_argument("--llm-api-key", default="", help="Bỏ trống để đọc từ .env")
    cli.add_argument("--llm-model", default=DEFAULT_LLM_MODEL, help="Model LLM (Mặc định: inclusionai/ling-2.6-flash)")
    cli.add_argument("--llm-url", default=DEFAULT_LLM_URL, help="Base URL API (Mặc định: https://openrouter.ai/api/v1)")
    cli.add_argument(
        "--rename-files",
        action="store_true",
        default=True,
        help="Đổi tên PDF gốc theo cột LINK đã phân tích (Mặc định: True)",
    )
    cli.add_argument(
        "--processed-dir",
        default="",
        help="Thư mục tự động tạo & di chuyển các file PDF đã xử lý vào đó",
    )
    cli.add_argument(
        "--rename-output-dir",
        default="",
        help="Thư mục lưu file sau rename (mặc định: cùng thư mục nguồn)",
    )
    cli.add_argument(
        "--copy-on-rename",
        action="store_true",
        help="Copy sang tên mới thay vì rename (giữ file cũ)",
    )
    args = cli.parse_args()

    selected_model = args.llm_model or TOKENROUTER_MODEL
    selected_url = args.llm_url or TOKENROUTER_BASE_URL

    print(f"LLM: {selected_model} @ {selected_url}")
    llm = LLMExtractor(
        LLMConfig(
            url=selected_url,
            model=selected_model,
            api_key=args.llm_api_key or load_tokenrouter_api_key(),
        )
    )

    dest_folder = args.processed_dir or args.rename_output_dir or None

    records, summary = run_pipeline(
        Path(args.input_folder),
        llm,
        limit=args.limit,
        output_debug_dir=args.output_debug_dir or None,
        output_xlsx=args.output_xlsx or None,
        rename_file=args.rename_files,
        rename_output_dir=dest_folder,
        copy_on_rename=args.copy_on_rename,
    )
    text = json.dumps(summary, ensure_ascii=False, indent=2)
    print(text)

    if args.output_json:
        Path(args.output_json).write_text(text, encoding="utf-8")
    if args.output_csv:
        export_records_csv(records, Path(args.output_csv))
    if args.output_xlsx:
        export_records_xlsx(records, Path(args.output_xlsx))
    if args.output_debug_dir:
        debug_dir = Path(args.output_debug_dir)
        debug_dir.mkdir(parents=True, exist_ok=True)
        for r in records:
            debug_file = debug_dir / f"{Path(r.source_file).stem}.md"
            debug_file.write_text(r.raw_text or "", encoding="utf-8")
            print(f"Đã lưu văn bản debug PDF: {debug_file}")


if __name__ == "__main__":
    main()
