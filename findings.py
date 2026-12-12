"""Sổ ghi nhận dành riêng cho quản trị viên: private/phat_hien.xlsx.

Mọi thứ pipeline tìm được và ghi vào các tệp Excel chính đều được ghi thêm vào đây, kèm nguồn (URL) và đoạn trích
nguyên văn, cùng các mục bị loại và lý do. Tệp nằm NGOÀI data/ và static/, không được commit (xem .gitignore);
chỉ server.py trả về cho quản trị viên đã đăng nhập (/api/admin/..., /admin/download).
"""
import os
import tempfile
import threading
from datetime import datetime

import openpyxl
from openpyxl.styles import Font

import config

PATH = config.PRIVATE_DIR / "phat_hien.xlsx"
_LOCK = threading.Lock()   # server.py chạy nhiều phòng song song trong các luồng riêng


def _safe(v):
    """Chống chèn công thức Excel: giá trị bắt đầu bằng = + - @ được ghi như chữ thường."""
    v = "" if v is None else str(v)
    return "'" + v if v[:1] in ("=", "+", "-", "@") else v


def _open():
    if PATH.exists():
        return openpyxl.load_workbook(PATH)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


def _sheet(wb, name, header):
    name = name[:31]
    if name in wb.sheetnames:
        return wb[name]
    ws = wb.create_sheet(name)
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = "A2"
    return ws


def _save(wb):
    PATH.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=PATH.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, PATH)
    finally:
        wb.close()
        if os.path.exists(tmp):
            os.remove(tmp)


def _now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def record_new_rows(group_name: str, fields: list, accepted: list) -> None:
    """fields: [(khóa, tiêu đề cột)]; accepted: các mục đã ghi (có _sheet, _url, quote)."""
    if not accepted:
        return
    header = ["Thời điểm", "Sheet đích"] + [h for _, h in fields] + ["Nguồn (URL)", "Đoạn trích nguyên văn"]
    with _LOCK:
        wb = _open()
        ws = _sheet(wb, f"Mới - {group_name}", header)
        for it in accepted:
            ws.append([_now(), _safe(it.get("_sheet"))] + [_safe(it.get(k)) for k, _ in fields]
                      + [_safe(it.get("_url")), _safe(it.get("quote"))])
        _save(wb)


def record_rejected(group_name: str, entries: list) -> None:
    if not entries:
        return
    with _LOCK:
        wb = _open()
        ws = _sheet(wb, "Bị loại", ["Thời điểm", "Nhóm", "Tên", "Nguồn (URL)", "Lý do"])
        for e in entries:
            ws.append([_now(), group_name, _safe(e.get("name")), _safe(e.get("url")), _safe("; ".join(e.get("reasons", [])))])
        _save(wb)


def record_cell_updates(entries: list) -> None:
    """entries: các Entry của agent.py đã ghi (new khác None)."""
    done = [e for e in entries if e.new is not None]
    if not done:
        return
    with _LOCK:
        wb = _open()
        ws = _sheet(wb, "Cập nhật ô", ["Thời điểm", "Nguồn dữ liệu", "Tên", "Cột", "Giá trị cũ", "Giá trị mới", "Nguồn (URL)"])
        for e in done:
            ws.append([_now(), _safe(e.source), _safe(e.name), _safe(e.column), _safe(e.old), _safe(e.new), _safe(e.url)])
        _save(wb)
