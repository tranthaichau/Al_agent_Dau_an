"""Bộ kiểm duyệt bắt buộc. Mọi giá trị mới phải qua toàn bộ các kiểm tra."""
import csv
import re
from dataclasses import dataclass, field

import config


@dataclass
class ValidationResult:
    ok: bool
    reasons: list[str] = field(default_factory=list)
    needs_format_fix: bool = False  # lỗi hình thức, có thể nhờ model sửa một lần


_ABBR_RE = [re.compile(p) for p in config.ABBREVIATIONS]
_DASH_RE = re.compile("[\u2013\u2014]")  # en dash, em dash
_PLACEHOLDER_RE = re.compile(
    r"(đang cập nhật|\bN/A\b|\bTBD\b|\?\?\?|^#|\*\*|`|^\s*[-*]\s|^[=@])",  # ^[=@]: chặn công thức Excel
    re.IGNORECASE | re.MULTILINE,
)


def load_valid_units(path=None) -> set[str]:
    """Đọc cột 'Phường/Xã mới' từ CSV tham chiếu (không lấy tên cũ, loại đơn vị hay mã)."""
    path = path or (config.REFERENCE_DIR / "phuong_xa_sau_sap_nhap.csv")
    units = set(config.EXTRA_VALID_UNITS)
    if not path.exists():
        return units
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            name = (row.get(config.NEW_UNIT_COLUMN) or "").strip()
            if name:
                units.add(name)
    return units


def count_words(text: str) -> int:
    return len(text.split())


def count_sentences(text: str) -> int:
    """Mỗi dòng gạch đầu dòng tính tối thiểu một câu."""
    total = 0
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        pieces = [p for p in re.split(r"(?<=[.!?])\s+", line) if p.strip()]
        total += max(1, len(pieces))
    return total


def check_abbreviations(text: str) -> list[str]:
    found = []
    for rx in _ABBR_RE:
        m = rx.search(text)
        if m:
            found.append(f"viết tắt bị cấm: '{m.group(0)}'")
    return found


def check_dashes(text: str) -> list[str]:
    return ["chứa gạch nối dài (em/en dash), hãy dùng dấu '-'"] if _DASH_RE.search(text) else []


def check_placeholder(text: str) -> list[str]:
    m = _PLACEHOLDER_RE.search(text)
    return [f"chứa giữ chỗ hoặc markdown: '{m.group(0)}'"] if m else []


def check_description(text: str, rules: dict | None = None) -> list[str]:
    """Số câu lấy từ config.DESCRIPTION_RULES của từng cột; không truyền thì dùng 3-5."""
    rules = rules or {}
    min_s, max_s = rules.get("min_sentences", 3), rules.get("max_sentences", 5)
    reasons = []
    words = count_words(text)
    lo = config.DESCRIPTION_MIN_WORDS * (1 - config.WORD_TOLERANCE)
    hi = config.DESCRIPTION_MAX_WORDS * (1 + config.WORD_TOLERANCE)
    if not (lo <= words <= hi):
        reasons.append(f"số từ {words} ngoài khoảng {int(lo)}-{int(hi)}")
    sents = count_sentences(text)
    if not (min_s <= sents <= max_s):
        reasons.append(f"số câu {sents} ngoài khoảng {min_s}-{max_s}")
    return reasons


def check_address(text: str, valid_units: set[str]) -> list[str]:
    """Địa chỉ phải chứa ít nhất một đơn vị có trong danh sách tham chiếu."""
    if not valid_units:
        return ["không có danh sách tham chiếu phường xã để xác thực"]
    if any(unit in text for unit in valid_units):
        return []
    return ["địa chỉ không chứa phường, xã hoặc đặc khu sau sáp nhập hợp lệ"]


def check_ticket_form(text: str, allowed_forms: set[str]) -> list[str]:
    """Hình thức vé phải khớp đúng từng ký tự với giá trị đã có."""
    allowed = allowed_forms | config.TICKET_FORM_FALLBACKS
    if text.strip() in allowed:
        return []
    return [f"hình thức vé '{text}' không khớp giá trị cho phép"]


def check_source(text: str, backend: str, source_info: dict | None) -> list[str]:
    """Kiểm tra nguồn theo backend.

    gemini_grounding: nguồn trả về phải thuộc danh sách tin cậy.
    ddgs: đoạn trích dẫn phải xuất hiện nguyên văn trong trang đã tải.
    """
    if source_info is None:
        return ["thiếu thông tin nguồn"]
    if backend == "gemini_grounding":
        urls = source_info.get("urls", [])
        if any(_is_trusted(u) for u in urls):
            return []
        return ["không có nguồn nào thuộc danh sách tin cậy"]
    if backend == "ddgs":
        quote = (source_info.get("quote") or "").strip()
        page = source_info.get("page_text") or ""
        if not quote:
            return ["thiếu đoạn trích dẫn"]
        if quote in page:
            return []
        return ["đoạn trích dẫn không xuất hiện nguyên văn trong trang nguồn"]
    return [f"backend không rõ: {backend}"]


def _is_trusted(url: str) -> bool:
    return config.is_trusted_url(url)


def validate_value(
    column: str,
    value: str,
    *,
    valid_units: set[str],
    allowed_ticket_forms: set[str],
    backend: str,
    source_info: dict | None,
    is_ticket_form: bool = False,
    is_address: bool = False,
) -> ValidationResult:
    """Chạy toàn bộ kiểm tra. Lỗi hình thức được đánh dấu để có thể sửa một lần."""
    if column in config.PROTECTED_COLUMNS:
        return ValidationResult(False, [f"cột '{column}' được bảo vệ"])

    fmt_reasons: list[str] = []
    fmt_reasons += check_abbreviations(value)
    fmt_reasons += check_dashes(value)
    fmt_reasons += check_placeholder(value)

    if column in config.DESCRIPTION_RULES:
        fmt_reasons += check_description(value, config.DESCRIPTION_RULES[column])
    if is_address:
        addr_reasons = check_address(value, valid_units)
    else:
        addr_reasons = []
    if is_ticket_form:
        fmt_reasons += check_ticket_form(value, allowed_ticket_forms)

    if fmt_reasons:
        return ValidationResult(False, fmt_reasons, needs_format_fix=True)
    if addr_reasons:
        return ValidationResult(False, addr_reasons, needs_format_fix=False)

    src_reasons = check_source(value, backend, source_info)
    if src_reasons:
        return ValidationResult(False, src_reasons, needs_format_fix=False)
    return ValidationResult(True, [])
