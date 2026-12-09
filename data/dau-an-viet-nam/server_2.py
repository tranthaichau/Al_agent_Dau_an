import asyncio, json, os, shutil, time, pathlib
import httpx
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook, load_workbook

BASE = pathlib.Path(__file__).parent
DATA = BASE / "data"
STATIC = BASE / "static"
(DATA / "backup").mkdir(parents=True, exist_ok=True)
STATIC.mkdir(exist_ok=True)
BATCH = 100
MAX_ROUNDS = int(os.environ.get("MAX_ROUNDS", "30"))
MIN_INTERVAL = float(os.environ.get("MIN_INTERVAL", "6"))

DEPTS = {
    "nhan_vat":   {"name": "Nhân vật",   "topic": "nhân vật lịch sử Việt Nam",       "cols": ["Tên", "Năm sinh/mất", "Mô tả", "Nguồn"]},
    "su_kien":    {"name": "Sự kiện",    "topic": "sự kiện lịch sử Việt Nam",        "cols": ["Tên", "Thời gian", "Mô tả", "Nguồn"]},
    "con_duong":  {"name": "Con đường",  "topic": "con đường nổi tiếng ở Việt Nam",  "cols": ["Tên", "Vị trí", "Mô tả", "Nguồn"]},
    "tran_chien": {"name": "Trận chiến", "topic": "trận đánh lịch sử Việt Nam",      "cols": ["Tên", "Thời gian", "Mô tả", "Nguồn"]},
    "dia_danh":   {"name": "Địa danh",   "topic": "địa danh Việt Nam",               "cols": ["Tên", "Tỉnh/Thành", "Mô tả", "Nguồn"]},
}
_run = os.environ.get("RUN_DEPTS", "dia_danh")
RUN = list(DEPTS) if _run == "all" else [k for k in _run.split(",") if k in DEPTS]

events: asyncio.Queue = asyncio.Queue()


def emit(dept, kind, **kw):
    events.put_nowait({"dept": dept, "kind": kind, "t": time.time(), **kw})
    print(f"[{dept}] {kind} {kw}", flush=True)


def _keys(env):
    return [k.strip() for k in os.environ.get(env, "").split(",") if k.strip()]


class Pool:
    def __init__(self):
        self.entries = []
        for prov, env in (("gemini", "GEMINI_API_KEYS"), ("groq", "GROQ_API_KEYS"), ("anthropic", "ANTHROPIC_API_KEY")):
            for k in _keys(env):
                self.entries.append({"prov": prov, "key": k, "until": 0.0, "dead": False})
        order = [p.strip() for p in os.environ.get("PROVIDER_ORDER", "gemini,groq,anthropic").split(",")]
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
        async with self.lock:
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


async def call_gemini(key, prompt):
    model = os.environ.get("GEMINI_MODEL", "gemini-2.5-flash")
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    body = {"contents": [{"parts": [{"text": prompt}]}], "tools": [{"google_search": {}}]}
    async with httpx.AsyncClient(timeout=120) as c:
        r = await c.post(url, json=body, headers={"x-goog-api-key": key})
        r.raise_for_status()
    parts = r.json()["candidates"][0]["content"]["parts"]
    return "".join(p.get("text", "") for p in parts)


async def call_groq(key, prompt):
    model = os.environ.get("GROQ_MODEL", "llama-3.3-70b-versatile")
    body = {"model": model, "messages": [{"role": "user", "content": prompt}], "temperature": 0.3}
    async with httpx.AsyncClient(timeout=120) as c:
        r = await c.post("https://api.groq.com/openai/v1/chat/completions", json=body,
                         headers={"Authorization": f"Bearer {key}"})
        r.raise_for_status()
    return r.json()["choices"][0]["message"]["content"]


async def call_anthropic(key, prompt):
    model = os.environ.get("ANTHROPIC_MODEL", "claude-haiku-5-5")
    body = {"model": model, "max_tokens": 4000, "messages": [{"role": "user", "content": prompt}],
            "tools": [{"type": "web_search_20250305", "name": "web_search", "max_uses": 2}]}
    async with httpx.AsyncClient(timeout=180) as c:
        r = await c.post("https://api.anthropic.com/v1/messages", json=body,
                         headers={"x-api-key": key, "anthropic-version": "2023-06-01"})
        r.raise_for_status()
    return "".join(b.get("text", "") for b in r.json()["content"] if b.get("type") == "text")


CALLERS = {"gemini": call_gemini, "groq": call_groq, "anthropic": call_anthropic}
pool = Pool()


def norm(s):
    return " ".join(str(s).lower().split())


def read_rows(key):
    f = DATA / f"{key}.xlsx"
    if not f.exists():
        return []
    ws = load_workbook(f).active
    return [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]


def write_rows(key, new_rows):
    f = DATA / f"{key}.xlsx"
    if f.exists():
        shutil.copy(f, DATA / "backup" / f"{key}_{int(time.time())}.xlsx")
        wb = load_workbook(f)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(DEPTS[key]["cols"])
    ncol = len(DEPTS[key]["cols"])
    for r in new_rows:
        ws.append((list(r) + [""] * ncol)[:ncol])
    wb.save(f)


async def search_batch(key, have_names, n=15):
    d = DEPTS[key]
    prompt = (
        f"Liệt kê {n} {d['topic']} CHƯA có trong danh sách sau (chỉ là tên): {list(have_names)[-200:]}\n"
        f"Trả về DUY NHẤT một mảng JSON, mỗi phần tử là mảng gồm các cột {d['cols']} "
        f"(cột Nguồn là URL nếu biết, nếu không biết thì để chuỗi rỗng, không bịa). "
        f"Không thêm chữ nào khác, không dùng markdown."
    )
    text = (await pool.ask(prompt)).replace("```json", "").replace("```", "").strip()
    return json.loads(text[text.index("["): text.rindex("]") + 1])


async def run_dept(key):
    for _ in range(MAX_ROUNDS):
        rows = read_rows(key)
        have = {norm(r[0]) for r in rows}
        emit(key, "search", total=len(rows))
        try:
            found = await search_batch(key, have)
        except Exception as e:
            emit(key, "error", msg=str(e)[:200])
            await asyncio.sleep(20)
            continue
        fresh, seen = [], set(have)
        for r in found:
            k = norm(r[0]) if isinstance(r, list) and r else ""
            if k and k not in seen:
                seen.add(k)
                fresh.append(r)
        emit(key, "review", added=len(fresh), dups=len(found) - len(fresh))
        if not fresh:
            emit(key, "done", total=len(rows))
            return
        write_rows(key, fresh)
        total = len(rows) + len(fresh)
        emit(key, "write", total=total, milestone=total // BATCH)
    emit(key, "done", total=len(read_rows(key)))


app = FastAPI()


@app.on_event("startup")
async def start():
    print("Khóa đã nạp:", pool.summary() or "KHÔNG CÓ", flush=True)
    for k in RUN:
        asyncio.create_task(run_dept(k))


@app.get("/events")
async def stream():
    async def gen():
        while True:
            e = await events.get()
            yield f"data: {json.dumps(e, ensure_ascii=False)}\n\n"
    return StreamingResponse(gen(), media_type="text/event-stream")


@app.get("/download/{key}")
def download(key: str):
    f = DATA / f"{key}.xlsx"
    if key not in DEPTS or not f.exists():
        raise HTTPException(404, "Chưa có file")
    return FileResponse(f, filename=f"{key}.xlsx")


app.mount("/", StaticFiles(directory=str(STATIC), html=True), name="static")