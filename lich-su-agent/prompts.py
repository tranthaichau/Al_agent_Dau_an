"""Prompt cho từng nhóm. Model chỉ trả JSON; agent tự kiểm duyệt trước khi ghi."""

SYSTEM = """Bạn là trợ lý kiểm chứng dữ liệu lịch sử của Thành phố Hồ Chí Minh, Bà Rịa - Vũng Tàu và Bình Dương.
Quy tắc tuyệt đối:
- Chỉ dùng thông tin có trong tài liệu nguồn được cung cấp. Không dùng kiến thức ngoài để bịa nguồn.
- Nếu tài liệu không xác nhận được thông tin, trả về status "no_change". Đừng đoán.
- Trích dẫn "quote" phải là đoạn nguyên văn, sao chép chính xác từ tài liệu, dưới 40 từ.
- Không viết tắt (TP., TP.HCM, BR-VT, UBND, v.v.). Không dùng gạch nối dài. Không dùng markdown.
- Địa chỉ sau sáp nhập chỉ dùng tên phường, xã, đặc khu có thật; không tự ghép tên mới.
- Chỉ trả về một đối tượng JSON, không có văn bản nào khác."""

OUTPUT_SCHEMA = """Trả về JSON đúng dạng:
{"status": "updated" | "no_change", "value": "<giá trị mới hoặc null>", "quote": "<đoạn nguyên văn hoặc null>", "sources": ["<url>"]}"""

_TEMPLATES = {
    "ban_do": """Nhóm: Bản đồ (con đường).
Đường: {name}
Cột cần kiểm chứng: {column}
Giá trị hiện tại: {current}
Hãy xác minh phạm vi, phường xã sau sáp nhập của con đường và đề xuất giá trị chính xác cho cột này.
""",
    "dia_danh": """Nhóm: Địa danh.
Địa danh: {name}
Cột cần cập nhật: {column}
Giá trị hiện tại: {current}
Viết theo chuẩn: 3 đến 5 câu, 80 đến 150 từ, không viết tắt, không markdown.
""",
    "nhan_vat": """Nhóm: Nhân vật lịch sử.
Họ và tên: {name}
Cột cần cập nhật: {column}
Giá trị hiện tại: {current}
Viết theo chuẩn: 3 đến 5 câu, 80 đến 150 từ, không viết tắt, không markdown.
""",
    "tran_chien": """Nhóm: Trận chiến.
Tên trận chiến: {name}
Cột cần cập nhật: {column}
Giá trị hiện tại: {current}
Viết theo chuẩn: 3 đến 5 câu, 80 đến 150 từ, không viết tắt, không markdown.
""",
    "su_kien": """Nhóm: Sự kiện lịch sử.
Tên sự kiện: {name}
Cột cần cập nhật: {column}
Giá trị hiện tại: {current}
Viết theo chuẩn: 3 đến 5 câu, 80 đến 150 từ, không viết tắt, không markdown.
""",
    "ve": """Nhóm: Vé tham quan.
Địa điểm: {name}
Cột cần cập nhật: {column}
Giá trị hiện tại: {current}
Hình thức vé chỉ được chọn từ các giá trị đã có trong cột, hoặc đúng "Không bán vé tham quan", hoặc đúng "Chưa có thông tin chính thức". Sai một ký tự là không hợp lệ.
""",
}


def build_prompt(group: str, *, name: str, column: str, current: str, allowed_forms: list[str] | None = None) -> str:
    body = _TEMPLATES[group].format(name=name, column=column, current=current or "(trống)")
    if group == "ve" and allowed_forms:
        body += "Các giá trị hình thức được phép: " + " | ".join(allowed_forms) + "\n"
    return f"{body}\n{OUTPUT_SCHEMA}"


FORMAT_FIX = """Đề xuất trước đó vi phạm quy tắc hình thức: {reasons}.
Hãy viết lại CHỈ về mặt hình thức (bỏ viết tắt, bỏ gạch dài, điều chỉnh độ dài hoặc số câu).
Không thêm dữ kiện mới, không tra cứu thêm, giữ nguyên nội dung đã có nguồn.
Đề xuất gốc: {value}
{OUTPUT_SCHEMA}"""
