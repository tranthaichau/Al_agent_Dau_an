"""Khóa tính năng xem và tải Excel sau đăng nhập quản trị.
Mã quản trị KHÔNG nằm trong mã nguồn: đặt bằng biến môi trường ADMIN_PASSWORD (tệp .env, đã nằm trong .gitignore).
Dùng:  python patch_admin_only.py   (chạy trong thư mục dự án; chạy lại nhiều lần vẫn an toàn)
"""
import pathlib

def load(p): return pathlib.Path(p).read_text(encoding="utf-8")
def save(p, s): pathlib.Path(p).write_text(s, encoding="utf-8")
def once(s, old, new, name):
    if new in s: return s
    assert s.count(old) == 1, f"{name}: không tìm thấy đúng một chỗ khớp: {old[:70]}"
    return s.replace(old, new)

# ---------- server.py ----------
s = load("server.py")
if '@app.get("/api/files", dependencies=[Depends(require_admin)])' not in s:
    a = s.index("# ---------------- Khu vực quản trị ----------------")
    b = s.index('@app.post("/api/admin/login")')
    block = s[a:b]
    s = s[:a] + s[b:]
    assert s.count("app = FastAPI()") == 1
    s = s.replace("app = FastAPI()", block + "app = FastAPI()", 1)   # require_admin phải được định nghĩa trước các route
    for old in ('@app.get("/api/files")', '@app.get("/api/data/{key}")', '@app.get("/download/{key}")', '@app.get("/download-all")'):
        assert s.count(old) == 1, old
        s = s.replace(old, old[:-1] + ', dependencies=[Depends(require_admin)])')
save("server.py", s)

# ---------- static/index.html ----------
h = load("static/index.html")
h = once(h, "document.querySelectorAll('#dock button').forEach(b => b.onclick = () => {\n  const p = document.getElementById(b.dataset.p);\n  b.classList.toggle('on', p.classList.toggle('open'));",
"""// Bảng dữ liệu Excel chỉ dành cho quản trị viên: cần máy chủ (LIVE) và mã quản trị đặt trên máy chủ (ADMIN_PASSWORD)
if (!LIVE) { const b0 = document.querySelector('#dock [data-p=datap]'); if (b0) b0.style.display = 'none'; }
async function adminLogin() {
  try {
    let r = await fetch('/api/admin/files');
    if (r.status === 503) { alert('Máy chủ chưa đặt ADMIN_PASSWORD.'); return false; }
    if (r.status === 401) {
      const pw = window.prompt('Nhập mã quản trị viên:'); if (!pw) return false;
      r = await fetch('/api/admin/login', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ password: pw }) });
      if (!r.ok) { const j = await r.json().catch(() => ({})); alert(j.detail || 'Đăng nhập thất bại'); return false; }
    }
    DP.admin = true; byId('dpAdm').textContent = '🔓 Thoát quản trị'; updateStats();
    return true;
  } catch (_) { alert('Không nối được máy chủ'); return false; }
}
document.querySelectorAll('#dock button').forEach(b => b.onclick = async () => {
  const p = document.getElementById(b.dataset.p);
  if (p.id === 'datap' && !p.classList.contains('open') && !DP.admin && !(await adminLogin())) return;
  b.classList.toggle('on', p.classList.toggle('open'));""", "dock")
h = once(h, "const r = await fetch(u); if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); };",
            "const r = await fetch(u); if (!r.ok) { if (r.status === 401) { admOut(); closeData(); } throw new Error('HTTP ' + r.status); } return r.json(); };", "dpGet")
h = once(h, "catch (_) {} admOut(); await dpFiles(); await dpLoad(); return; }",
            "catch (_) {} admOut(); closeData(); updateStats(); return; }", "logout")
h = once(h, "${LIVE && d.total ? ` <a href=", "${LIVE && DP.admin && d.total ? ` <a href=", "stats-link")
h = once(h, "${LIVE && d.total ? `<div><a style", "${LIVE && DP.admin && d.total ? `<div><a style", "card-link")
save("static/index.html", h)
print("Đã vá server.py và static/index.html")
