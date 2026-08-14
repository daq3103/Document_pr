from __future__ import annotations

import re
import shutil
from pathlib import Path
from src.models import ExtractionRecord


def _sanitize_filename_part(value: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "-", value).strip()
    cleaned = re.sub(r"\s+", "-", cleaned)
    cleaned = re.sub(r"-{2,}", "-", cleaned).strip("-._ ")
    return cleaned or "NA"


def generate_renamed_filename(record: ExtractionRecord) -> str:
    so_qd = record.so_quyet_dinh or "KhongSo"
    so_qd_clean = _sanitize_filename_part(so_qd)

    tinh = record.tinh or "KTT"
    tinh_clean = _sanitize_filename_part(tinh)

    ngay = record.ngay_phat_hanh or record.ngay_hieu_luc or "KhongNgay"
    ngay_clean = _sanitize_filename_part(ngay.replace("/", "-"))

    return f"{so_qd_clean}_{tinh_clean}_{ngay_clean}.pdf"


def rename_pdf_by_link(
    source_pdf: str | Path,
    link_name: str | None,
    *,
    output_dir: str | Path | None = None,
    copy: bool = False,
) -> Path:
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
