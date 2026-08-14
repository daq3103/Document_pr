from __future__ import annotations

import os
from pathlib import Path

DEFAULT_LLM_URL = os.getenv("LLM_URL", "https://openrouter.ai/api/v1")
DEFAULT_LLM_MODEL = os.getenv("LLM_MODEL", "inclusionai/ling-2.6-flash")

TOKENROUTER_BASE_URL = DEFAULT_LLM_URL
TOKENROUTER_MODEL = DEFAULT_LLM_MODEL


def load_tokenrouter_api_key() -> str:
    key = os.getenv("OPENROUTER_API_KEY") or os.getenv("TOKENROUTER_API_KEY") or os.getenv("OPENAI_API_KEY")
    if key:
        return key.strip().strip('"').strip("'")

    # Tìm file .env ở thư mục gốc dự án
    env_path = Path(__file__).resolve().parent.parent / ".env"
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
