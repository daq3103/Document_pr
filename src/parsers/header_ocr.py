from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any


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
