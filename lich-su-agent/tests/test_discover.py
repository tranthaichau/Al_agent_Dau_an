"""Kiểm thử ngoại tuyến cho discover_02.py: không cần khóa API, không cần mạng."""
import json
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import config  # noqa: E402
import discover_02 as d  # noqa: E402
import retriever  # noqa: E402
import validator  # noqa: E402
from llm import LLMResponse  # noqa: E402

BIO = (
    "Ông sinh ra trong một gia đình nông dân yêu nước tại vùng đất giàu truyền thống cách mạng ở miền Nam. "
    "Từ thời trẻ, ông tham gia phong trào đấu tranh chống thực dân và sớm đứng vào hàng ngũ cách mạng. "
    "Trong nhiều năm hoạt động bí mật, ông đảm nhiệm nhiều trọng trách trong tổ chức và góp phần quan trọng vào phong trào địa phương. "
    "Cuộc đời ông gắn liền với những chiến công và sự hy sinh của thế hệ đồng chí đi trước trên mảnh đất này."
)
QUOTE = "Ông sinh ra trong một gia đình nông dân yêu nước"
UNITS = {"Phường Bến Thành"}


class Doc:
    def __init__(self, url, text):
        self.url = url
        self.text = text


class Client:
    model = "fake"

    def __init__(self, items):
        self.items = items

    def generate(self, prompt, *, system="", grounding=False):
        return LLMResponse(text=json.dumps({"items": self.items}, ensure_ascii=False))


def _isolate(tmp_path, monkeypatch):
    monkeypatch.setattr(d, "BACKUP_DIR", tmp_path / "backup")
    monkeypatch.setattr(d, "DISCOVERY_LOG", tmp_path / "logs" / "discovery_log.md")
    monkeypatch.setattr(config, "LOGS_DIR", tmp_path / "logs")
    monkeypatch.setattr(validator, "load_valid_units", lambda *a, **k: UNITS)


def make_nhan_vat(path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "9_Nhan_Vat_Lich_Su"
    ws["A1"] = "DANH SÁCH"
    headers = ["Số thứ tự", "Tên nhân vật lịch sử", "Năm sinh - Năm mất",
               "Quê quán", "Vai trò khái quát", "Tiểu sử"]
    for i, h in enumerate(headers, start=1):
        ws.cell(4, i).value = h
    ws.cell(5, 1).value = "001"
    ws.cell(5, 2).value = "Hồ Chí Minh (Nguyễn Tất Thành)"
    ws.cell(5, 3).value = "1890 - 1969"
    ws.cell(5, 4).value = "Nghệ An"
    ws.cell(5, 5).value = "Lãnh tụ"
    ws.cell(5, 6).value = "cũ"
    wb.save(path)


def make_ve(path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "7_Diem_Mua_Ve"
    ws["A1"] = "DANH SÁCH"
    headers = ["Số thứ tự", "Tên địa danh đầy đủ", "Phân loại / Cấp xếp hạng",
               "Địa chỉ sau sáp nhập (Khu vực)", "Lịch sử hình thành", "Hình thức Vé tham quan & Mức vé"]
    for i, h in enumerate(headers, start=1):
        ws.cell(4, i).value = h
    ws.cell(5, 1).value = "1"
    ws.cell(5, 2).value = "Dinh Độc Lập"
    ws.cell(5, 3).value = "Di tích Quốc gia đặc biệt"
    ws.cell(5, 4).value = "Số 135 đường Nam Kỳ Khởi Nghĩa, Phường Bến Thành"
    ws.cell(5, 5).value = "cũ"
    ws.cell(5, 6).value = "Có bán vé (Thu phí)"
    wb.save(path)


def test_normalize_drops_parentheses_and_diacritics():
    assert d.normalize_name("Hồ Chí Minh (Nguyễn Tất Thành)") == "ho chi minh"


def test_nhan_vat_appends_one_and_backs_up(tmp_path, monkeypatch):
    _isolate(tmp_path, monkeypatch)
    data = tmp_path / "data"
    data.mkdir()
    path = data / "nhan_vat.xlsx"
    make_nhan_vat(path)
    g = d.GROUPS["nhan_vat"]
    doc = Doc("https://baotanglichsu.vn/a", BIO)
    monkeypatch.setattr(retriever, "gather", lambda q, max_docs=3: [doc])

    items = [
        {"name": "Người Mới", "years": "1900 - 1950", "origin": "Long An",
         "role": "Chiến sĩ", "biography": BIO, "quote": QUOTE},
        {"name": "Hồ Chí Minh", "years": "1890 - 1969", "origin": "Nghệ An",
         "role": "Lãnh tụ", "biography": BIO, "quote": QUOTE},
    ]
    entries = d.discover_group(Client(items), g, data, limit=5, dry_run=False)
    added = [e for e in entries if e["status"] == "added"]
    assert [e["name"] for e in added] == ["Người Mới"]

    wb = openpyxl.load_workbook(path)
    ws = wb.active
    assert ws.cell(6, 1).value == "002"
    assert ws.cell(6, 2).value == "Người Mới"
    assert ws.max_row == 6
    wb.close()
    assert len(list((tmp_path / "backup").glob("nhan_vat_*.xlsx"))) == 1


def test_ve_rejects_unknown_ticket_and_unknown_address(tmp_path, monkeypatch):
    _isolate(tmp_path, monkeypatch)
    data = tmp_path / "data"
    data.mkdir()
    path = data / "ve.xlsx"
    make_ve(path)
    g = d.GROUPS["ve"]
    doc = Doc("https://baotanglichsu.vn/v", BIO)
    monkeypatch.setattr(retriever, "gather", lambda q, max_docs=3: [doc])

    good = {"name": "Bảo tàng Mới", "category": "Di tích cấp thành phố",
            "address": "Số 1 Lê Lợi, Phường Bến Thành", "history": BIO,
            "ticket": "Có bán vé (Thu phí)", "quote": QUOTE}
    bad_ticket = dict(good, name="Điểm B", ticket="Vé tự do")
    bad_addr = dict(good, name="Điểm C", address="Số 1, Phường Tự Chế")
    entries = d.discover_group(Client([good, bad_ticket, bad_addr]), g, data, limit=5, dry_run=True)
    statuses = {e["name"]: e["status"] for e in entries}
    assert statuses["Bảo tàng Mới"] == "added"
    assert statuses["Điểm B"] == "bị loại"
    assert statuses["Điểm C"] == "bị loại"
    reasons = " ".join(sum((e.get("reasons", []) for e in entries), []))
    assert "hình thức vé" in reasons
    assert "địa chỉ" in reasons


def test_dry_run_leaves_file_unchanged(tmp_path, monkeypatch):
    _isolate(tmp_path, monkeypatch)
    data = tmp_path / "data"
    data.mkdir()
    path = data / "nhan_vat.xlsx"
    make_nhan_vat(path)
    before = path.read_bytes()
    doc = Doc("https://baotanglichsu.vn/a", BIO)
    monkeypatch.setattr(retriever, "gather", lambda q, max_docs=3: [doc])
    items = [{"name": "Người Mới", "years": "1900 - 1950", "origin": "Long An",
              "role": "Chiến sĩ", "biography": BIO, "quote": QUOTE}]
    d.discover_group(Client(items), d.GROUPS["nhan_vat"], data, limit=5, dry_run=True)
    assert path.read_bytes() == before
    assert not (tmp_path / "backup").exists()


if __name__ == "__main__":
    import pytest
    sys.exit(pytest.main([__file__, "-v"]))
