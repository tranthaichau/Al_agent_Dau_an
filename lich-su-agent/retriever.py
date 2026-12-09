"""Tra cứu miễn phí trong nguồn tin cậy bằng backend ddgs.

Luồng: tìm kiếm -> lọc theo tên miền tin cậy -> tải trang -> trả về văn bản để model trích dẫn.
Nếu bị giới hạn tốc độ hoặc không tải được trang, trả về danh sách rỗng, không bao giờ đoán.
"""
import re
from dataclasses import dataclass
from urllib.parse import urlparse

import requests

import config

_HEADERS = {"User-Agent": "Mozilla/5.0 (lich-su-agent; historical data verification)"}


@dataclass
class Document:
    url: str
    title: str
    text: str


def is_trusted(url: str) -> bool:
    host = (urlparse(url).hostname or "").lower()
    return any(host == s or host.endswith("." + s) for s in config.TRUSTED_DOMAIN_SUFFIXES)


def search_trusted(query: str, max_results: int = 8) -> list[dict]:
    """Tìm kiếm DuckDuckGo và giữ lại kết quả thuộc nguồn tin cậy."""
    try:
        from ddgs import DDGS  # noqa: WPS433
    except ImportError:
        return []
    results: list[dict] = []
    try:
        with DDGS() as ddgs:
            for item in ddgs.text(query, max_results=max_results):
                url = item.get("href") or item.get("url") or ""
                if is_trusted(url):
                    results.append({"url": url, "title": item.get("title", "")})
    except Exception:  # noqa: BLE001 - giới hạn tốc độ hoặc chặn IP: bỏ qua, không đoán
        return []
    return results


def fetch_page(url: str) -> str:
    """Tải và rút gọn văn bản trang. Trả về chuỗi rỗng nếu thất bại."""
    try:
        r = requests.get(url, headers=_HEADERS, timeout=15)
        r.raise_for_status()
    except requests.RequestException:
        return ""
    html = r.text
    html = re.sub(r"(?is)<(script|style|noscript).*?>.*?</\1>", " ", html)
    text = re.sub(r"(?s)<[^>]+>", " ", html)
    text = re.sub(r"[ \t\r\f\v]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text).strip()
    return text[: config.MAX_PAGE_CHARS]


def gather(query: str, max_docs: int = 3) -> list[Document]:
    docs: list[Document] = []
    for hit in search_trusted(query):
        text = fetch_page(hit["url"])
        if text:
            docs.append(Document(url=hit["url"], title=hit["title"], text=text))
        if len(docs) >= max_docs:
            break
    return docs


def quote_in_documents(quote: str, docs: list[Document]) -> Document | None:
    """Trả về tài liệu chứa đúng đoạn trích dẫn nguyên văn, hoặc None."""
    q = (quote or "").strip()
    if not q:
        return None
    for d in docs:
        if q in d.text:
            return d
    return None
