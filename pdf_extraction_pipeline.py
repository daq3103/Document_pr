"""
Backward-compatible wrapper entrypoint for pdf_extraction_pipeline.
Delegates logic to modular packages under `src/`.
"""

from src.config import (
    DEFAULT_LLM_MODEL,
    DEFAULT_LLM_URL,
    TOKENROUTER_BASE_URL,
    TOKENROUTER_MODEL,
    load_tokenrouter_api_key,
)
from src.exporters import build_excel_row, export_records_csv, export_records_xlsx
from src.llm import (
    LLMExtractor,
    build_extraction_prompt,
    chunk_text,
    merge_extracted_dict,
    parse_llm_json,
)
from src.models import ExtractionRecord, LLMConfig
from src.parsers import HeaderEasyOcrExtractor, PdfInspectorParser
from src.pipeline import main, process_pdf_file, run_pipeline
from src.processors import (
    _sanitize_filename_part,
    apply_llm_result,
    generate_renamed_filename,
    mark_review_if_incomplete,
    rename_pdf_by_link,
    rename_record_source_pdf,
    sanitize_and_fallback_record,
)

__all__ = [
    "DEFAULT_LLM_URL",
    "DEFAULT_LLM_MODEL",
    "TOKENROUTER_BASE_URL",
    "TOKENROUTER_MODEL",
    "LLMConfig",
    "ExtractionRecord",
    "PdfInspectorParser",
    "HeaderEasyOcrExtractor",
    "LLMExtractor",
    "load_tokenrouter_api_key",
    "chunk_text",
    "merge_extracted_dict",
    "build_extraction_prompt",
    "parse_llm_json",
    "apply_llm_result",
    "sanitize_and_fallback_record",
    "generate_renamed_filename",
    "_sanitize_filename_part",
    "rename_pdf_by_link",
    "rename_record_source_pdf",
    "mark_review_if_incomplete",
    "build_excel_row",
    "export_records_xlsx",
    "export_records_csv",
    "process_pdf_file",
    "run_pipeline",
    "main",
]

if __name__ == "__main__":
    main()
