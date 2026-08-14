from __future__ import annotations

from dataclasses import dataclass, field
from src.config import DEFAULT_LLM_MODEL, DEFAULT_LLM_URL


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
