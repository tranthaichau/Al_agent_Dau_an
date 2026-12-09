import asyncio, json, os, shutil, time, pathlib
from anthropic import AsyncAnthropic
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook, load_workbook

client = AsyncAnthropic()          # đọc khóa từ biến môi trường ANTHROPIC_API_KEY
MODEL = "claude-sonnet-5-5"
BASE = pathlib.Path(__file__).parent
DATA = BASE / "data"
STATIC = BASE / "static"
(DATA / "backup").mkdir(parents=True, exist_ok=True)
STATIC.mkdir(exist_ok=True)
BATCH = 100

DEPTS = {
    "nhan_vat":   {"name": "Nhân vật",   "topic": "nhân vật lịch sử Việt Nam",       "cols": ["Tên", "Năm sinh/mất", "Mô tả"]},
    "su_kien":    {"name": "Sự kiện",    "topic": "sự kiện lịch sử Việt Nam",        "cols": ["Tên", "Thời gian", "Mô tả"]},
    "con_duong":  {"name": "Con đường",  "topic": "con đường nổi tiếng ở Việt Nam",  "cols": ["Tên", "Vị trí", "Mô tả"]},
    "tran_chien": {"name": "Trận chiến", "topic": "trận đánh lịch sử Việt Nam",      "cols": ["Tên", "Thời gian", "Mô tả"]},
    "dia_danh":   {"name": "Địa danh",   "topic": "địa danh Việt Nam",               "cols": ["Tên", "Tỉnh/Thành", "Mô tả"]},
}

# Mặc định chỉ chạy phòng Địa danh để thử và đỡ tốn chi phí.
# Chạy cả 5 phòng:  set RUN_DEPTS=all   (hoặc export RUN_DEPTS=all)
_run = os.environ.get("RUN_DEPTS", "dia_danh")
RUN = list(DEPTS) if _run == "all" else [k for k in _run.split(",") if k in DEPTS]

events: asyncio.Queue = asyncio.Queue()


def emit(dept, kind, **kw):
    events.put_nowait({"dept": dept, "kind": kind, "t": time.time(), **kw})
    print(f"[{dept}] {kind} {kw}", flush=True)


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
        shutil.copy(f, DATA / "backup" / f"{key}_{int(time.time())}.xlsx")  # sao lưu bản cũ
        wb = load_workbook(f)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(DEPTS[key]["cols"])
    for r in new_rows:
        ws.append(r)
    wb.save(f)


async def search_batch(key, have_names, n=20):
    d = DEPTS[key]
    prompt = (
        f"Tìm {n} {d['topic']} CHƯA có trong danh sách sau (chỉ liệt kê tên): "
        f"{list(have_names)[-300:]}\n"
        f"Trả về DUY NHẤT một mảng JSON, mỗi phần tử là mảng {d['cols']}. Không thêm chữ nào khác."
    )
    r = await client.messages.create(
        model=MODEL,
        max_tokens=4000,
        tools=[{"type": "web_search_20250305", "name": "web_search", "max_uses": 5}],
        messages=[{"role": "user", "content": prompt}],
    )
    text = "".join(b.text for b in r.content if b.type == "text")
    text = text.replace("```json", "").replace("```", "").strip()
    return json.loads(text[text.index("["): text.rindex("]") + 1])


async def run_dept(key):
    while True:
        rows = read_rows(key)
        have = {norm(r[0]) for r in rows}
        emit(key, "search", total=len(rows))
        try:
            found = await search_batch(key, have)
        except Exception as e:
            emit(key, "error", msg=str(e))
            await asyncio.sleep(30)
            continue
        fresh, seen = [], set(have)
        for r in found:  # Kiểm duyệt: loại trùng
            k = norm(r[0]) if r else ""
            if k and k not in seen:
                seen.add(k)
                fresh.append(r)
        emit(key, "review", added=len(fresh), dups=len(found) - len(fresh))
        if not fresh:
            emit(key, "done", total=len(rows))
            return
        write_rows(key, fresh)  # Ghi file
        total = len(rows) + len(fresh)
        emit(key, "write", total=total, milestone=total // BATCH)
        await asyncio.sleep(2)


app = FastAPI()


@app.on_event("startup")
async def start():
    for k in RUN:
        asyncio.create_task(run_dept(k))


@app.get("/events")  # luồng sự kiện cho trang 3D
async def stream():
    async def gen():
        while True:
            e = await events.get()
            yield f"data: {json.dumps(e, ensure_ascii=False)}\n\n"
    return StreamingResponse(gen(), media_type="text/event-stream")


@app.get("/download/{key}")  # xuất file xlsx
def download(key: str):
    f = DATA / f"{key}.xlsx"
    if key not in DEPTS or not f.exists():
        raise HTTPException(404, "Chưa có file")
    return FileResponse(f, filename=f"{key}.xlsx")


app.mount("/", StaticFiles(directory=str(STATIC), html=True), name="static")
