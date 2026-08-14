from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any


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
