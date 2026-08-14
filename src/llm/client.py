from __future__ import annotations

import queue
import sys
import time
from typing import Any

from src.config import TOKENROUTER_BASE_URL, load_tokenrouter_api_key
from src.llm.prompts import build_extraction_prompt, chunk_text, merge_extracted_dict, parse_llm_json
from src.models import LLMConfig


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
