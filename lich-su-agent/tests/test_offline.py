"""Kiểm thử ngoại tuyến: không cần khóa API, không cần mạng."""
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import config  # noqa: E402
import validator  # noqa: E402
import agent  # noqa: E402

GOOD_DESC = (
    "Đây là câu mở đầu của đoạn mô tả mẫu dùng để kiểm tra bộ kiểm duyệt, với nội dung đủ dài để tiến gần tới khoảng số từ quy định cho mỗi ô. "
    "Câu thứ hai tiếp tục bổ sung thông tin nền để đoạn văn có cấu trúc giống một mô tả lịch sử thật, gồm bối cảnh, thời điểm và vai trò. "
    "Câu thứ ba mô tả ý nghĩa và tác động của sự việc đối với địa phương trong giai đoạn tương ứng, nhằm kiểm tra việc đếm từ theo khoảng trắng. "
    "Câu cuối khép lại đoạn văn và xác nhận rằng số câu nằm trong khoảng ba đến năm câu theo đúng chuẩn đã đặt ra cho dự án."
)


def test_abbreviation_blocked():
    assert validator.check_abbreviations("Thuộc TP.HCM hiện nay")
    assert validator.check_abbreviations("Ủy ban UBND phường")
    assert validator.check_abbreviations("Tên riêng VNeID thì được phép") == []


def test_dash_blocked():
    assert validator.check_dashes("Bà Rịa – Vũng Tàu")
    assert validator.check_dashes("Bà Rịa - Vũng Tàu") == []


def test_description_length():
    assert validator.check_description("Quá ngắn.")
    assert validator.check_description(GOOD_DESC) == []


def test_placeholder_blocked():
    assert validator.check_placeholder("đang cập nhật")
    assert validator.check_placeholder("N/A")


def test_address_requires_valid_unit():
    units = {"Phường Bến Nghé"}
    assert validator.check_address("Số 1, Phường Bến Nghé", units) == []
    assert validator.check_address("Số 1, Phường Tự Chế", units)


def test_ticket_form_exact_match():
    forms = {"Vé thường"}
    assert validator.check_ticket_form("Vé thường", forms) == []
    assert validator.check_ticket_form("Vé thuong", forms)
    assert validator.check_ticket_form("Không bán vé tham quan", forms) == []


def test_ddgs_quote_must_appear_in_page():
    info = {"quote": "câu có thật", "page_text": "trang có câu có thật ở đây"}
    assert validator.check_source("x", "ddgs", info) == []
    info = {"quote": "câu bịa đặt", "page_text": "trang khác"}
    assert validator.check_source("x", "ddgs", info)


def test_grounding_requires_trusted_domain():
    assert validator.check_source("x", "gemini_grounding", {"urls": ["https://example.com/a"]})
    assert validator.check_source("x", "gemini_grounding", {"urls": ["https://baotanglichsu.vn/a"]}) == []


def test_safe_write_keeps_structure(tmp_path):
    p = tmp_path / "t.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    ws["A1"] = "Số thứ tự"
    ws["B1"] = "Tên"
    ws["A2"] = 1
    ws["B2"] = "cũ"
    ws.merge_cells("C1:D1")
    wb.save(p)
    agent.safe_write_cells(p, [("S", 2, 2, "mới")], None)
    wb2 = openpyxl.load_workbook(p)
    assert wb2["S"]["B2"].value == "mới"
    assert "C1:D1" in [str(r) for r in wb2["S"].merged_cells.ranges]


def test_mock_run_does_not_touch_data(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    class A:
        data_dir = None
        out_dir = None
        mock = True
        dry_run = False
        sheet = "all"
        limit = 1
        backend = "ddgs"
        model = None
    assert agent.run(A()) == 0
    assert (tmp_path / "out_mock" / "update_report.md").exists()


if __name__ == "__main__":
    import pytest
    sys.exit(pytest.main([__file__, "-v"]))
