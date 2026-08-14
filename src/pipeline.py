from __future__ import annotations

import os
os.environ["TORCH_COMPILE_DISABLE"] = "1"
os.environ["TORCHDCHDYNAMO_DISABLE"] = "1"
os.environ["TORCHDYNAMO_DISABLE"] = "1"

import argparse
import gc
import json
import shutil
import sys
from pathlib import Path
from typing import Any

from src.config import DEFAULT_LLM_MODEL, DEFAULT_LLM_URL, TOKENROUTER_BASE_URL, TOKENROUTER_MODEL, load_tokenrouter_api_key
from src.exporters import build_excel_row, export_records_csv, export_records_xlsx
from src.llm import LLMExtractor
from src.models import LLMConfig, ExtractionRecord
from src.parsers import HeaderEasyOcrExtractor, PdfInspectorParser
from src.processors import (
    apply_llm_result,
    mark_review_if_incomplete,
    rename_record_source_pdf,
    sanitize_and_fallback_record,
)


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

        # Tự động lưu định kỳ vào Excel mỗi 5 file
        if output_xlsx and len(records) > 0 and (len(records) % 5 == 0 or idx == total_count):
            try:
                export_records_xlsx(records, Path(output_xlsx))
                sys.stderr.write(f"[AUTO-SAVE] Đã tự động lưu {len(records)} bản ghi vào Excel: {output_xlsx}\n")
            except Exception as save_exc:
                sys.stderr.write(f"[CẢNH BÁO AUTO-SAVE] Không thể lưu Excel tự động: {save_exc}\n")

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
