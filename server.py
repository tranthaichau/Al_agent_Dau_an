"""
Máy chủ giao diện: chạy pipeline khám phá THẬT (discover.py) và phát sự kiện cho static/index.html.

Luồng mỗi phòng ban: retriever (tìm trang tin cậy) -> model liệt kê mục kèm đoạn trích -> validator
(kiểm duyệt từng cột, đoạn trích phải có nguyên văn trong trang) -> sao lưu -> thêm dòng vào Excel thật
trong data/ -> nhật ký logs/discovery_log.md. Máy chủ không tự ghi gì ngoài discover.py.

Khóa là khóa CỦA BẠN, đặt trong biến môi trường (nhiều khóa cách nhau bằng dấu phẩy):
  GEMINI_API_KEYS, GROQ_API_KEYS, OPENROUTER_API_KEYS, MISTRAL_API_KEYS, OPENAI_API_KEYS,
  CUSTOM_API_KEYS + CUSTOM_BASE_URL + CUSTOM_MODEL (chuẩn OpenAI), ANTHROPIC_API_KEY (tùy chọn, trả phí)
Đổi model: GEMINI_MODEL (dùng chung với agent.py qua config.py), GROQ_MODEL, OPENROUTER_MODEL,
MISTRAL_MODEL, OPENAI_MODEL, ANTHROPIC_MODEL.
Thứ tự ưu tiên: PROVIDER_ORDER (mặc định gemini,groq,openrouter,mistral,custom,openai,anthropic).
Tra cứu web do retriever.py (ddgs) đảm nhiệm nên mọi nhà cung cấp đều dùng được, không cần công cụ tìm kiếm riêng.

Quản trị viên: đặt ADMIN_PASSWORD (bắt buộc để bật). Sổ ghi nhận private/phat_hien.xlsx (mọi mục tìm được kèm nguồn,
đoạn trích, mục bị loại) chỉ xem và tải được sau khi đăng nhập; không nằm trong data/ hay static/.

Chạy:  uvicorn server:app --port 8000   rồi mở http://localhost:8000
Biến: RUN_DEPTS (mặc định dia_danh; "all" = 5 phòng; hoặc liệt kê nhan_vat,su_kien,ban_do,tran_chien,dia_danh),
      ROUND_LIMIT (số dòng tối đa mỗi lượt, mặc định 10), MAX_ROUNDS, MIN_INTERVAL, IDLE_ROUNDS.
"""
import asyncio
import hmac
import io
import json
import os
import pathlib
import secrets
import time
import zipfile

import httpx
import openpyxl
from fastapi import Depends, FastAPI, HTTPException, Query, Request
from fastapi.responses import FileResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import config
import discover
import findings
from agent import find_header
from llm import LLMResponse, QuotaExhausted, ServiceError

BASE = pathlib.Path(__file__).parent
DATA = config.DATA_DIR
STATIC = BASE / "static"
DATA.mkdir(parents=True, exist_ok=True)
STATIC.mkdir(exist_ok=True)
BATCH = 100
MAX_ROUNDS = int(os.environ.get("MAX_ROUNDS", "30"))        # trần số lượt mỗi phòng
MIN_INTERVAL = float(os.environ.get("MIN_INTERVAL", "6"))   # giây tối thiểu giữa 2 lần gọi AI
ROUND_LIMIT = int(os.environ.get("ROUND_LIMIT", "10"))      # số dòng mới tối đa mỗi lượt
IDLE_ROUNDS = int(os.environ.get("IDLE_ROUNDS", "2"))       # số lượt liên tiếp không thêm được gì thì coi là hết

# 5 phòng của giao diện = 5 nhóm của discover.py (khóa trùng khóa nhóm, tệp trùng config.SOURCES)
WEB_DEPTS = ["nhan_vat", "su_kien", "ban_do", "tran_chien", "dia_danh"]
ALIASES = {"con_duong": "ban_do"}   # tên cũ
_run = os.environ.get("RUN_DEPTS", "dia_danh")
RUN = WEB_DEPTS if _run == "all" else [ALIASES.get(k.strip(), k.strip()) for k in _run.split(",")]
RUN = [k for k in RUN if k in discover.GROUPS]

# khóa tệp (tên không đuôi) -> nhãn, chỉ gồm các tệp của pipeline (tránh lộ tệp tạm .xlsx khi đang ghi)
KNOWN = {pathlib.Path(g.file).stem: g.name for g in discover.GROUPS.values()}

subscribers: set = set()   # mỗi trình duyệt đang mở /events có một hàng đợi riêng


def emit(dept, kind, **kw):
    ev = {"dept": dept, "kind": kind, "t": time.time(), **kw}
    for q in list(subscribers):
        q.put_nowait(ev)
    print(f"[{dept}] {kind} {kw}", flush=True)


# ---------------- Bộ chuyển khóa ----------------
def _keys(env):
    return [k.strip() for k in os.environ.get(env, "").split(",") if k.strip()]


class Pool:
    def __init__(self):
        self.entries = []   # {"prov", "key", "until", "dead"}
        for prov, env in (("gemini", "GEMINI_API_KEYS"), ("groq", "GROQ_API_KEYS"), ("openrouter", "OPENROUTER_API_KEYS"),
                          ("mistral", "MISTRAL_API_KEYS"), ("custom", "CUSTOM_API_KEYS"), ("openai", "OPENAI_API_KEYS"),
                          ("anthropic", "ANTHROPIC_API_KEY")):
            for k in _keys(env):
                self.entries.append({"prov": prov, "key": k, "until": 0.0, "dead": False})
        if not any(e["prov"] == "gemini" for e in self.entries) and os.environ.get("GEMINI_API_KEY"):
            self.entries.append({"prov": "gemini", "key": os.environ["GEMINI_API_KEY"], "until": 0.0, "dead": False})
        order = [p.strip() for p in os.environ.get("PROVIDER_ORDER", "gemini,groq,openrouter,mistral,custom,openai,anthropic").split(",")]
        self.entries.sort(key=lambda e: order.index(e["prov"]) if e["prov"] in order else 99)
        self.lock = asyncio.Lock()
        self.last = 0.0

    def summary(self):
        c = {}
        for e in self.entries:
            c[e["prov"]] = c.get(e["prov"], 0) + 1
        return c

    async def ask(self, prompt):
        if not self.entries:
            raise RuntimeError("Chưa có khóa nào. Đặt GEMINI_API_KEYS / GROQ_API_KEYS / ANTHROPIC_API_KEY.")
        async with self.lock:   # gọi lần lượt, giữ khoảng cách tối thiểu
            while True:
                now = time.time()
                live = [e for e in self.entries if not e["dead"]]
                if not live:
                    raise RuntimeError("Mọi khóa đều bị từ chối (401/403). Kiểm tra lại khóa.")
                ready = [e for e in live if e["until"] <= now]
                if not ready:
                    wait = min(e["until"] for e in live) - now
                    print(f"Mọi khóa đang chờ hạn mức, đợi {int(wait)+1}s...", flush=True)
                    await asyncio.sleep(wait + 1)
                    continue
                gap = MIN_INTERVAL - (now - self.last)
                if gap > 0:
                    await asyncio.sleep(gap)
                e = ready[0]
                try:
                    self.last = time.time()
                    return await CALLERS[e["prov"]](e["key"], prompt)
                except httpx.HTTPStatusError as ex:
                    code = ex.response.status_code
                    if code in (401, 403):
                        e["dead"] = True
                        print(f"Khóa {e['prov']} bị từ chối ({code}), bỏ qua.", flush=True)
                    elif code in (402, 429):
                        ra = ex.response.headers.get("retry-after")
                        e["until"] = time.time() + (float(ra) if ra and ra.replace('.', '').isdigit() else 65)
                        print(f"Khóa {e['prov']} hết hạn mức ({code}), chuyển khóa khác.", flush=True)
                    else:
                        e["until"] = time.time() + 20
                        print(f"Khóa {e['prov']} lỗi {code}, tạm nghỉ 20s.", flush=True)
                except (httpx.TimeoutException, httpx.TransportError):
                    e["until"] = time.time() + 20
                except RuntimeError as ex:
                    e["dead"] = True
                    print(f"Bỏ qua khóa {e['prov']}: {ex}", flush=True)


async def call_gemini(key, prompt):
    model = config.GEMINI_MODEL   # cùng model với agent.py; đổi bằng biến GEMINI_MODEL
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    body = {"contents": [{"parts": [{"text": prompt}]}], "generationConfig": {"temperature": 0.2}}
    async with httpx.AsyncClient(timeout=120) as c:
        r = await c.post(url, json=body, headers={"x-goog-api-key": key})
        r.raise_for_status()
    parts = r.json()["candidates"][0]["content"]["parts"]
    return "".join(p.get("text", "") for p in parts)


COMPAT = {   # (địa chỉ gốc, biến chọn model, model mặc định) - dịch vụ theo chuẩn OpenAI
    "groq":       ("https://api.groq.com/openai/v1", "GROQ_MODEL", "llama-3.3-70b-versatile"),
    "openrouter": ("https://openrouter.ai/api/v1", "OPENROUTER_MODEL", "meta-llama/llama-3.3-70b-instruct:free"),
    "mistral":    ("https://api.mistral.ai/v1", "MISTRAL_MODEL", "mistral-small-latest"),
    "openai":     ("https://api.openai.com/v1", "OPENAI_MODEL", "gpt-4o-mini"),
    "custom":     ("", "CUSTOM_MODEL", ""),
}


def make_compat(prov):
    async def call(key, prompt):
        base, menv, mdef = COMPAT[prov]
        if prov == "custom":
            base = os.environ.get("CUSTOM_BASE_URL", "").rstrip("/")
        model = os.environ.get(menv) or mdef
        if not base or not model:
            raise RuntimeError(f"{prov}: thiếu địa chỉ hoặc model (đặt CUSTOM_BASE_URL và CUSTOM_MODEL)")
        body = {"model": model, "messages": [{"role": "user", "content": prompt}], "temperature": 0.2}
        async with httpx.AsyncClient(timeout=120) as c:
            r = await c.post(f"{base}/chat/completions", json=body, headers={"Authorization": f"Bearer {key}"})
            r.raise_for_status()
        return r.json()["choices"][0]["message"]["content"]
    return call


async def call_anthropic(key, prompt):
    model = os.environ.get("ANTHROPIC_MODEL") or "claude-haiku-5-5"
    body = {"model": model, "max_tokens": 4000, "temperature": 0.2,
            "messages": [{"role": "user", "content": prompt}]}
    async with httpx.AsyncClient(timeout=180) as c:
        r = await c.post("https://api.anthropic.com/v1/messages", json=body,
                         headers={"x-api-key": key, "anthropic-version": "2023-06-01"})
        r.raise_for_status()
    return "".join(b.get("text", "") for b in r.json()["content"] if b.get("type") == "text")


CALLERS = {"gemini": call_gemini, "anthropic": call_anthropic, **{p: make_compat(p) for p in COMPAT}}
pool = Pool()


class PoolClient:
    """Cầu nối: discover.py gọi client.generate() đồng bộ (trong luồng riêng), còn Pool chạy bất đồng bộ trên vòng lặp chính."""

    model = "pool"

    def __init__(self, loop):
        self.loop = loop

    def generate(self, prompt: str, *, system: str = "", grounding: bool = False) -> LLMResponse:
        full = f"{system}\n\n{prompt}" if system else prompt
        fut = asyncio.run_coroutine_threadsafe(pool.ask(full), self.loop)
        try:
            return LLMResponse(text=fut.result())
        except RuntimeError as ex:      # hết khóa hoặc mọi khóa bị từ chối
            raise QuotaExhausted(str(ex)) from ex
        except Exception as ex:         # noqa: BLE001 - phản hồi lỗi định dạng, v.v.
            raise ServiceError(str(ex)) from ex


# ---------------- Dữ liệu (đọc Excel thật của pipeline) ----------------
_cache: dict = {}   # đường dẫn -> (mtime_ns, {sheet: (header, rows)})


def read_book(path: pathlib.Path) -> dict:
    mt = path.stat().st_mtime_ns
    hit = _cache.get(path)
    if hit and hit[0] == mt:
        return hit[1]
    wb = openpyxl.load_workbook(path, data_only=True)
    book = {}
    for ws in wb.worksheets:
        hr, _ = find_header(ws, config.HEADER_MARKER)
        hr = hr or 1
        ncol = ws.max_column
        header = [str(ws.cell(hr, c).value or "").strip() for c in range(1, ncol + 1)]
        rows = [["" if v is None else str(v) for v in r]
                for r in ws.iter_rows(min_row=hr + 1, max_col=ncol, values_only=True)
                if any(v not in (None, "") for v in r)]
        book[ws.title] = (header, rows)
    wb.close()
    _cache[path] = (mt, book)
    return book


def rows_total(key: str) -> int:
    """Số mục duy nhất trong tệp (theo tên đã chuẩn hóa, gộp các sheet bản sao) - cùng cách discover.py tính trùng."""
    group = next(g for g in discover.GROUPS.values() if pathlib.Path(g.file).stem == key)
    path = DATA / group.file
    if not path.exists():
        return 0
    wb, known = discover.load_workbook_info(path, group)
    wb.close()
    return len(known)


async def run_dept(key, loop):
    group = discover.GROUPS[key]
    if not (DATA / group.file).exists():
        emit(key, "error", msg=f"chưa có data/{group.file}")
        emit(key, "done", total=0)
        return
    client = PoolClient(loop)
    idle = 0
    for _ in range(MAX_ROUNDS):
        emit(key, "search", total=rows_total(group_key(group)))
        entries = await asyncio.to_thread(discover.discover_group, client, group, DATA, ROUND_LIMIT, False)
        discover.log_entries(group.name, entries, {"model": client.model, "mode": "web"})
        added = [e for e in entries if e["status"] == "added"]
        rejected = [e for e in entries if e["status"] == "bị loại"]
        stopped = [e for e in entries if e["status"] == "dừng"]
        emit(key, "review", added=len(added), dups=len(rejected))   # dups = mọi mục bị loại (trùng tên hoặc không đạt kiểm duyệt)
        if added:
            idle = 0
            total = rows_total(group_key(group))
            emit(key, "write", total=total, milestone=total // BATCH, names=[e["name"] for e in added])
        if stopped:
            reason = (stopped[0].get("reasons") or ["không rõ"])[0]
            emit(key, "error", msg=reason[:200])
            if reason.startswith("Hết hạn mức"):   # Pool báo hết khóa: không thử lại vô ích
                break
            await asyncio.sleep(20)
            continue
        if not added:
            idle += 1
            if idle >= IDLE_ROUNDS:
                break
            await asyncio.sleep(30)   # trang bị giới hạn tốc độ có thể chỉ tạm thời, thử lại trước khi kết luận hết mục
    emit(key, "done", total=rows_total(group_key(group)))


def group_key(group) -> str:
    return pathlib.Path(group.file).stem


app = FastAPI()


@app.on_event("startup")
async def start():
    print("Khóa đã nạp:", pool.summary() or "KHÔNG CÓ", flush=True)
    loop = asyncio.get_running_loop()
    for k in RUN:
        asyncio.create_task(run_dept(k, loop))


@app.get("/events")
async def stream():
    async def gen():
        q: asyncio.Queue = asyncio.Queue()
        subscribers.add(q)
        try:
            for k in RUN:   # trình duyệt mới nối vào biết ngay số dòng hiện có
                e = {"dept": k, "kind": "search", "t": time.time(), "total": rows_total(group_key(discover.GROUPS[k]))}
                yield f"data: {json.dumps(e, ensure_ascii=False)}\n\n"
            while True:
                try:
                    e = await asyncio.wait_for(q.get(), 15)
                except asyncio.TimeoutError:
                    yield ": ping\n\n"   # giữ kết nối, phát hiện sớm khi trình duyệt đã đóng
                    continue
                yield f"data: {json.dumps(e, ensure_ascii=False)}\n\n"
        finally:
            subscribers.discard(q)
    return StreamingResponse(gen(), media_type="text/event-stream")


def _path(key: str) -> pathlib.Path:
    f = DATA / f"{key}.xlsx"
    if key not in KNOWN or not f.exists():
        raise HTTPException(404, "Chưa có file")
    return f


@app.get("/api/files")
def api_files():
    files = []
    for key, label in KNOWN.items():
        f = DATA / f"{key}.xlsx"
        if f.exists():
            book = read_book(f)
            files.append({"key": key, "label": label, "file": f.name,
                          "sheets": [{"name": n, "rows": len(rows)} for n, (_, rows) in book.items()]})
    return {"files": files}


def _page(book: dict, sheet: str, q: str, offset: int, limit: int) -> dict:
    names = list(book)
    sheet = sheet if sheet in book else names[0]
    header, rows = book[sheet]
    ql = q.strip().lower()
    hit = [r for r in rows if ql in " ".join(r).lower()] if ql else rows
    return {"sheet": sheet, "sheets": names, "header": header, "rows": hit[offset:offset + limit],
            "total": len(rows), "filtered": len(hit), "offset": offset}


@app.get("/api/data/{key}")
def api_data(key: str, sheet: str = "", q: str = "", offset: int = Query(0, ge=0), limit: int = Query(100, ge=1, le=500)):
    return _page(read_book(_path(key)), sheet, q, offset, limit)


@app.get("/download/{key}")
def download(key: str):
    return FileResponse(_path(key), filename=f"{key}.xlsx")


@app.get("/download-all")
def download_all():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for key in KNOWN:
            f = DATA / f"{key}.xlsx"
            if f.exists():
                z.write(f, f"{key}.xlsx")
    return Response(buf.getvalue(), media_type="application/zip",
                    headers={"Content-Disposition": 'attachment; filename="du_lieu_lich_su.zip"'})


# ---------------- Khu vực quản trị ----------------
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "")
SESSION_TTL = 8 * 3600
sessions: dict = {}    # mã phiên -> thời điểm hết hạn
failures: dict = {}    # địa chỉ -> [số lần sai, thời điểm sai gần nhất]


class Login(BaseModel):
    password: str


def require_admin(request: Request):
    if not ADMIN_PASSWORD:
        raise HTTPException(503, "Chưa đặt ADMIN_PASSWORD trên máy chủ")
    exp = sessions.get(request.cookies.get("admin") or "")
    if not exp or exp < time.time():
        raise HTTPException(401, "Cần đăng nhập quản trị")


@app.post("/api/admin/login")
async def admin_login(body: Login, request: Request):
    if not ADMIN_PASSWORD:
        raise HTTPException(503, "Chưa đặt ADMIN_PASSWORD trên máy chủ")
    who = request.client.host if request.client else "?"
    n, last = failures.get(who, [0, 0.0])
    if n >= 5 and time.time() - last < 300:
        raise HTTPException(429, "Sai quá nhiều lần, thử lại sau 5 phút")
    if not hmac.compare_digest(body.password.encode(), ADMIN_PASSWORD.encode()):
        failures[who] = [n + 1, time.time()]
        await asyncio.sleep(1)   # làm chậm dò mật khẩu
        raise HTTPException(401, "Sai mật khẩu")
    failures.pop(who, None)
    now = time.time()
    for t in [t for t, e in sessions.items() if e < now]:
        sessions.pop(t, None)
    token = secrets.token_urlsafe(32)
    sessions[token] = now + SESSION_TTL
    resp = Response(json.dumps({"ok": True}), media_type="application/json")
    resp.set_cookie("admin", token, max_age=SESSION_TTL, httponly=True, samesite="strict",
                    secure=request.url.scheme == "https")
    return resp


@app.post("/api/admin/logout")
def admin_logout(request: Request):
    sessions.pop(request.cookies.get("admin") or "", None)
    resp = Response(json.dumps({"ok": True}), media_type="application/json")
    resp.delete_cookie("admin")
    return resp


@app.get("/api/admin/files", dependencies=[Depends(require_admin)])
def admin_files():
    if not findings.PATH.exists():
        return {"files": []}
    book = read_book(findings.PATH)
    return {"files": [{"key": "__admin", "label": "🔒 Phát hiện (quản trị)", "file": findings.PATH.name,
                       "sheets": [{"name": n, "rows": len(rows)} for n, (_, rows) in book.items()]}]}


@app.get("/api/admin/data", dependencies=[Depends(require_admin)])
def admin_data(sheet: str = "", q: str = "", offset: int = Query(0, ge=0), limit: int = Query(100, ge=1, le=500)):
    if not findings.PATH.exists():
        raise HTTPException(404, "Chưa có dữ liệu phát hiện")
    return _page(read_book(findings.PATH), sheet, q, offset, limit)


@app.get("/admin/download", dependencies=[Depends(require_admin)])
def admin_download():
    if not findings.PATH.exists():
        raise HTTPException(404, "Chưa có dữ liệu phát hiện")
    return FileResponse(findings.PATH, filename="phat_hien.xlsx", headers={"Cache-Control": "no-store"})


app.mount("/", StaticFiles(directory=str(STATIC), html=True), name="static")
