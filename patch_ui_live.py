"""Vá giao diện và máy chủ: báo rõ chế độ mô phỏng, và chạy đủ 5 phòng mặc định.
Dùng:  python patch_ui_live.py          (chạy trong thư mục dự án; chạy lại nhiều lần vẫn an toàn)
"""
import pathlib

def patch(path, pairs):
    p = pathlib.Path(path); s = p.read_text(encoding="utf-8")
    for old, new in pairs:
        if new in s:
            continue
        assert s.count(old) == 1, f"{path}: không tìm thấy đúng một chỗ khớp: {old[:60]}"
        s = s.replace(old, new)
    p.write_text(s, encoding="utf-8")

patch("static/index.html", [(
    "const SKY = dark ? 0x0f1217 : 0xbfe3f5;",
    "if (!LIVE) { const t = document.getElementById('title'); t.textContent += ' · MÔ PHỎNG, KHÔNG GHI EXCEL'; t.style.background = '#fde68a'; t.style.color = '#7c2d12'; t.title = 'Mở bằng http://localhost:8000 sau khi chạy uvicorn server:app để dùng dữ liệu thật'; }\nconst SKY = dark ? 0x0f1217 : 0xbfe3f5;")])
patch("server.py", [(
    'os.environ.get("RUN_DEPTS", "dia_danh")',
    'os.environ.get("RUN_DEPTS", "all")')])
print("Đã vá static/index.html và server.py")
