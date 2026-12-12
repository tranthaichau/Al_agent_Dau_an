"""Gọi Gemini: giới hạn tốc độ, thử lại, phân loại lỗi hạn mức, client giả để kiểm thử."""
import json
import os
import re
import time
from dataclasses import dataclass

import config


class QuotaExhausted(Exception):
    """Hết hạn mức (RPD hoặc tài khoản). Dừng cả lượt chạy."""


class ServiceError(Exception):
    """Lỗi tạm thời của dịch vụ sau khi đã thử lại đủ số lần."""


@dataclass
class LLMResponse:
    text: str
    raw: dict | None = None


def classify_error(exc: Exception) -> str:
    """Phân loại lỗi.

    quota: hết hạn mức tài khoản hoặc theo ngày. Không thử lại, dừng ngay.
    rate: vượt giới hạn theo phút. Chờ rồi thử lại.
    """
    msg = str(exc).lower()
    is_429 = "429" in msg or "resource_exhausted" in msg or "quota" in msg
    if is_429:
        if "per minute" in msg or "per_minute" in msg or "retry in" in msg:
            return "rate"
        if ("resource_exhausted" in msg or "exceeded your current quota" in msg
                or "per day" in msg or "daily" in msg or "per_day" in msg):
            return "quota"
        return "rate"
    if "not found" in msg and "model" in msg:
        return "model"
    if "grounding" in msg or "not supported" in msg:
        return "grounding_unavailable"
    return "transient"


class RateLimiter:
    def __init__(self, delay: float):
        self.delay = delay
        self._last = 0.0

    def wait(self):
        now = time.monotonic()
        gap = now - self._last
        if gap < self.delay:
            time.sleep(self.delay - gap)
        self._last = time.monotonic()


class GeminiClient:
    """Client thật, dùng google-genai. Import muộn để kiểm thử không cần thư viện."""

    def __init__(self, model: str | None = None, api_key: str | None = None):
        from google import genai  # noqa: WPS433

        # GEMINI_API_KEY (CLI, GitHub Actions) hoặc khóa đầu tiên của GEMINI_API_KEYS (server.py)
        multi = [k.strip() for k in os.environ.get("GEMINI_API_KEYS", "").split(",") if k.strip()]
        key = api_key or os.environ.get("GEMINI_API_KEY") or (multi[0] if multi else None)
        if not key:
            raise RuntimeError("Thiếu GEMINI_API_KEY (hoặc GEMINI_API_KEYS)")
        self._client = genai.Client(api_key=key)
        self.model = model or config.GEMINI_MODEL
        self.limiter = RateLimiter(config.REQUEST_DELAY_SECONDS)

    def generate(self, prompt: str, *, system: str = "", grounding: bool = False) -> LLMResponse:
        from google.genai import types  # noqa: WPS433

        tools = [types.Tool(google_search=types.GoogleSearch())] if grounding else None
        cfg = types.GenerateContentConfig(
            system_instruction=system or None,
            tools=tools,
            temperature=0.2,
        )
        last_exc: Exception | None = None
        for attempt in range(1, config.MAX_RETRIES + 1):
            self.limiter.wait()
            try:
                resp = self._client.models.generate_content(
                    model=self.model, contents=prompt, config=cfg
                )
                return LLMResponse(text=resp.text or "", raw=resp.model_dump())
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
                kind = classify_error(exc)
                if kind == "quota":
                    raise QuotaExhausted(str(exc)) from exc
                if kind in ("model", "grounding_unavailable"):
                    raise
                time.sleep(min(2 ** attempt, 30))
        raise ServiceError(str(last_exc))


class FakeClient:
    """Client giả: trả về JSON hợp lệ tối thiểu để kiểm thử luồng mà không gọi API."""

    model = "fake-model"

    def __init__(self, fail_mode: str | None = None):
        self.fail_mode = fail_mode
        self.calls = 0

    def generate(self, prompt: str, *, system: str = "", grounding: bool = False) -> LLMResponse:
        self.calls += 1
        if self.fail_mode == "quota":
            raise QuotaExhausted("fake quota")
        if self.fail_mode == "service":
            raise ServiceError("fake service error")
        payload = {"status": "no_change", "value": None, "sources": [], "quote": None}
        return LLMResponse(text=json.dumps(payload, ensure_ascii=False))


def parse_json_response(text: str) -> dict | None:
    """Lấy khối JSON đầu tiên trong phản hồi, bỏ hàng rào markdown nếu có."""
    cleaned = re.sub(r"```(?:json)?", "", text).strip()
    start, end = cleaned.find("{"), cleaned.rfind("}")
    if start == -1 or end == -1:
        return None
    try:
        return json.loads(cleaned[start : end + 1])
    except json.JSONDecodeError:
        return None
