"""Cấu hình trung tâm: nguồn dữ liệu, hạn mức, quy tắc kiểm duyệt, nguồn tin cậy."""
import os
from pathlib import Path
from urllib.parse import urlparse

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
REFERENCE_DIR = DATA_DIR / "reference"
# Ô đầu của hàng tiêu đề trong mọi tệp Excel; agent.py, discover.py và server.py cùng dùng giá trị này
HEADER_MARKER = "Số thứ tự"
PRIVATE_DIR = BASE_DIR / "private"  # sổ ghi nhận chỉ dành cho quản trị viên; KHÔNG nằm trong data/ hay static/ nên không bị tải công khai
BACKUP_DIR = BASE_DIR / "backup"  # sao lưu trước mỗi lần ghi (discover.py và server.py dùng chung)
NEW_UNIT_COLUMN = "Phường/Xã mới (từ 1/7/2025)"
LOGS_DIR = BASE_DIR / "logs"
REPORT_PATH = LOGS_DIR / "update_report.md"
AUDIT_REPORT_PATH = LOGS_DIR / "audit_report.md"
PROGRESS_PATH = LOGS_DIR / "progress.json"

# ---- Model và tra cứu ----
GEMINI_MODEL = os.environ.get("GEMINI_MODEL") or "gemini-3.5-flash-lite"
SEARCH_BACKEND = os.environ.get("SEARCH_BACKEND") or "auto"  # auto | gemini_grounding | ddgs
MAX_RETRIES = int(os.environ.get("MAX_RETRIES", "3"))
REQUEST_DELAY_SECONDS = float(os.environ.get("REQUEST_DELAY_SECONDS", "7"))
BATCH_SIZE = int(os.environ.get("BATCH_SIZE", "5"))
MAX_PAGE_CHARS = 12000  # giới hạn văn bản trang đưa cho model

# ---- Nguồn dữ liệu: nhóm logic -> tệp Excel + sheet + vị trí cột ----
# header_marker: ô đầu tiên của hàng tiêu đề (agent tự dò hàng này)
SOURCES = {
    # Tên cột khớp theo tiền tố (không phân biệt hoa thường), vì tiêu đề thật dài hơn.
    "ban_do": {
        "file": "ban_do.xlsx", "sheet": None, "header_marker": HEADER_MARKER,
        "prompt_key": "ban_do", "name_col": "Tên con đường lịch sử",
    },
    # dia_danh.xlsx có 6 sheet. Ba sheet theo khu vực là nguồn chính; ba sheet theo cấp là bản sao.
    "dia_danh_binh_duong": {
        "file": "dia_danh.xlsx", "sheet": "4_Tron_Bo_66_DT_Binh_Duong", "header_marker": HEADER_MARKER,
        "prompt_key": "dia_danh", "name_col": "Tên địa danh đầy đủ", "primary": True,
    },
    "dia_danh_ba_ria": {
        "file": "dia_danh.xlsx", "sheet": "5_Tron_Bo_49_DT_BR_VT", "header_marker": HEADER_MARKER,
        "prompt_key": "dia_danh", "name_col": "Tên địa danh đầy đủ", "primary": True,
    },
    "dia_danh_tphcm": {
        "file": "dia_danh.xlsx", "sheet": "6_Tron_Bo_219_DT_TPHCM_Cu", "header_marker": HEADER_MARKER,
        "prompt_key": "dia_danh", "name_col": "Tên địa danh đầy đủ", "primary": True,
    },
    "nhan_vat": {
        "file": "nhan_vat.xlsx", "sheet": None, "header_marker": HEADER_MARKER,
        "prompt_key": "nhan_vat", "name_col": "Tên nhân vật lịch sử",
    },
    "tran_chien": {
        "file": "tran_chien.xlsx", "sheet": None, "header_marker": HEADER_MARKER,
        "prompt_key": "tran_chien", "name_col": "Tên trận chiến",
    },
    "su_kien": {
        "file": "su_kien.xlsx", "sheet": None, "header_marker": HEADER_MARKER,
        "prompt_key": "su_kien", "name_col": "Tên sự kiện kỷ niệm",
    },
    "ve": {
        "file": "ve.xlsx", "sheet": None, "header_marker": HEADER_MARKER,
        "prompt_key": "ve", "name_col": "Tên địa danh đầy đủ",
    },
}

# Cột chỉ được đọc để làm ngữ cảnh, không bao giờ bị ghi (khớp theo tiền tố)
PROTECTED_COLUMNS = {HEADER_MARKER}

# Cột cần kiểm chứng: tên chuẩn -> tiền tố tiêu đề thật trong Excel
TARGET_PREFIXES = {
    "Địa chỉ": ("Địa chỉ sau sáp nhập", "Địa điểm sau sáp nhập"),
    "Hình thức vé": ("Hình thức Vé tham quan",),
}

# ---- Quy tắc mô tả chính ----
DESCRIPTION_RULES = {
    "Tiểu sử": {"min_sentences": 3, "max_sentences": 5},
    "Giới thiệu khái quát": {"min_sentences": 3, "max_sentences": 5},
    "Bối cảnh lịch sử": {"min_sentences": 3, "max_sentences": 5},
    "Ý nghĩa lịch sử": {"min_sentences": 3, "max_sentences": 5},
    "Lịch sử hình thành": {"min_sentences": 3, "max_sentences": 5},
}
DESCRIPTION_MIN_WORDS = 80
DESCRIPTION_MAX_WORDS = 150
WORD_TOLERANCE = 0.10  # cho phép lệch 10 phần trăm

# ---- Viết tắt bị cấm (regex, phân biệt hoa thường có chủ đích) ----
ABBREVIATIONS = [
    r"\bTP\.\s?HCM\b", r"\bTP\.", r"\bTPHCM\b", r"\bBR-VT\b", r"\bBD\b",
    r"\bVN\b", r"\bQH\b", r"\bTW\b", r"\bv\.v\.", r"\bvv\b", r"đ/c",
    r"\bks\.", r"\bUBND\b", r"\bHĐND\b", r"\bCCCD\b", r"\.\.\.", r"…",
]

# Đơn vị đã được xác minh thủ công nhưng chưa có trong CSV tham chiếu
EXTRA_VALID_UNITS: list[str] = []

# ---- Vé: các giá trị hình thức được phép ----
TICKET_FORM_FALLBACKS = {"Không bán vé tham quan", "Chưa có thông tin chính thức"}

# ---- Nguồn tin cậy (hậu tố tên miền) ----
TRUSTED_DOMAIN_SUFFIXES = [
    "gov.vn", "dangcongsan.vn", "tuoitre.vn", "vnexpress.net", "nhandan.vn",
    "qdnd.vn", "baotanglichsu.vn", "baotphcm.com.vn", "hcmcpv.org.vn",
    "thuvienphapluat.vn", "unesco.org", "wikipedia.org",
    # Đã xác nhận qua kết quả tìm kiếm: Học viện Chính trị quốc gia HCM và Cổng thông tin Chính phủ
    "hcma.vn", "hcma.edu.vn", "chinhphu.vn",
    # Đã xác nhận: trang tạp chí của Viện KHXH vùng Nam Bộ (nơi nhận bài)
    "tapchikhxhhcm.org.vn",
]

# ---- Trạng thái kiểm chứng ----
VERIFICATION_STATUSES = [
    "Đã cập nhật (có nguồn xác thực)",
    "Giữ nguyên (chưa có nguồn xác thực)",
    "Giữ nguyên (không có thay đổi cần thiết)",
    "Giữ nguyên (đề xuất không đạt kiểm duyệt)",
    "Giữ nguyên (lỗi khi gọi dịch vụ)",
]


def is_trusted_url(url: str) -> bool:
    """Một nơi duy nhất quyết định tên miền tin cậy (retriever.py và validator.py cùng gọi)."""
    host = (urlparse(url or "").hostname or "").lower()
    return any(host == s or host.endswith("." + s) for s in TRUSTED_DOMAIN_SUFFIXES)
