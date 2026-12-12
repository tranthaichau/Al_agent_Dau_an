"""Chạy discover.py liên tục, không cần can thiệp.

Mỗi vòng đi qua mọi nhóm (kể cả Vé), thêm tối đa --limit dòng mới mỗi nhóm.
- Nhiều khóa: GEMINI_API_KEYS=k1,k2,... Khóa hết hạn mức ngày bị cho nghỉ đến khi hạn mức làm mới.
- Hết hạn mức mọi khóa: ngủ đến khi khóa sớm nhất dùng lại được, rồi tự chạy tiếp.
- Nhóm không thêm được gì liên tiếp --idle-rounds vòng thì nghỉ --cooldown giờ rồi thử lại.
- Dừng sạch bằng Ctrl+C hoặc SIGTERM (systemd stop). Mọi lần ghi vẫn qua kiểm duyệt và sao lưu của discover.py.

Chạy:  python run_forever.py            (cần GEMINI_API_KEY hoặc GEMINI_API_KEYS)
       python run_forever.py --mock --once   (thử luồng, không gọi API)
"""
import argparse
import os
import signal
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import config
import discover
from llm import FakeClient, GeminiClient, QuotaExhausted, ServiceError

STOP = False


def _stop(*_):
    global STOP
    STOP = True
    print("Nhận tín hiệu dừng, kết thúc sau bước hiện tại...", flush=True)


def next_quota_reset(now: datetime | None = None) -> float:
    """Hạn mức theo ngày của Gemini làm mới quanh nửa đêm giờ Thái Bình Dương; lấy 08:05 UTC cho chắc."""
    now = now or datetime.now(timezone.utc)
    reset = now.replace(hour=8, minute=5, second=0, microsecond=0)
    if reset <= now:
        reset += timedelta(days=1)
    return reset.timestamp()


class RotatingClient:
    """Xoay vòng nhiều khóa Gemini. Giao diện giống GeminiClient để discover.py dùng được."""

    def __init__(self, keys: list[str], model: str | None, factory=None):
        factory = factory or (lambda k: GeminiClient(model=model, api_key=k))
        self.clients = [{"c": factory(k), "until": 0.0} for k in keys]
        self.model = self.clients[0]["c"].model if self.clients else (model or config.GEMINI_MODEL)

    def earliest_ready(self) -> float:
        return min(e["until"] for e in self.clients)

    def generate(self, prompt, *, system="", grounding=False):
        now = time.time()
        ready = [e for e in self.clients if e["until"] <= now]
        for e in ready:
            try:
                return e["c"].generate(prompt, system=system, grounding=grounding)
            except QuotaExhausted:
                e["until"] = next_quota_reset()
                print("Một khóa hết hạn mức ngày, chuyển khóa khác.", flush=True)
        raise QuotaExhausted("mọi khóa đều hết hạn mức")


def load_keys() -> list[str]:
    keys = [k.strip() for k in os.environ.get("GEMINI_API_KEYS", "").split(",") if k.strip()]
    single = os.environ.get("GEMINI_API_KEY", "").strip()
    if single and single not in keys:
        keys.append(single)
    return keys


def sleep_until(ts: float, why: str):
    wait = max(0.0, ts - time.time())
    print(f"{why}: ngủ {int(wait // 60)} phút.", flush=True)
    end = time.time() + wait
    while not STOP and time.time() < end:
        time.sleep(min(30, max(0.0, end - time.time())))


def run_round(client, names, data_dir, limit, state, args) -> int:
    """Một vòng qua các nhóm. Trả về số dòng đã thêm. Đặt state['quota'] = True nếu hết hạn mức."""
    added_total = 0
    for key in names:
        if STOP:
            break
        st = state.setdefault(key, {"idle": 0, "until": 0.0})
        if st["until"] > time.time():
            continue
        group = discover.GROUPS[key]
        if not (data_dir / group.file).exists():
            print(f"[{group.name}] bỏ qua: chưa có {group.file}", flush=True)
            continue
        try:
            entries = discover.discover_group(client, group, data_dir, limit, False)
        except Exception as exc:  # noqa: BLE001 - một nhóm lỗi không làm chết cả tiến trình
            print(f"[{group.name}] lỗi: {exc}", flush=True)
            time.sleep(30)
            continue
        discover.log_entries(group.name, entries, {"model": client.model, "mode": "liên tục"})
        added = sum(1 for e in entries if e["status"] == "added")
        stopped = [e for e in entries if e["status"] == "dừng"]
        added_total += added
        print(f"[{group.name}] thêm {added} mục mới", flush=True)
        if added:
            st["idle"] = 0
        else:
            st["idle"] += 1
            if st["idle"] >= args.idle_rounds:
                st["until"] = time.time() + args.cooldown_hours * 3600
                st["idle"] = 0
                print(f"[{group.name}] hết mục mới, nghỉ {args.cooldown_hours} giờ.", flush=True)
        if stopped and any("hạn mức" in r for e in stopped for r in e.get("reasons", [])):
            state["quota"] = True
            break
    return added_total


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Chạy khám phá liên tục")
    p.add_argument("--groups", default="all", help="all hoặc danh sách cách nhau bằng dấu phẩy: " + ",".join(discover.GROUPS))
    p.add_argument("--limit", type=int, default=discover.LIMIT_PER_GROUP)
    p.add_argument("--idle-rounds", type=int, default=2)
    p.add_argument("--cooldown-hours", type=float, default=6.0)
    p.add_argument("--round-pause", type=float, default=60.0, help="giây nghỉ giữa hai vòng")
    p.add_argument("--max-rounds", type=int, default=0, help="0 là không giới hạn")
    p.add_argument("--once", action="store_true", help="chỉ chạy một vòng")
    p.add_argument("--mock", action="store_true")
    p.add_argument("--model", default=None)
    p.add_argument("--data-dir", default=None)
    args = p.parse_args(argv)

    signal.signal(signal.SIGINT, _stop)
    signal.signal(signal.SIGTERM, _stop)

    data_dir = Path(args.data_dir) if args.data_dir else config.DATA_DIR
    names = list(discover.GROUPS) if args.groups == "all" else [g.strip() for g in args.groups.split(",")]
    bad = [n for n in names if n not in discover.GROUPS]
    if bad:
        print("Nhóm không hợp lệ:", ", ".join(bad))
        return 1
    limit = min(args.limit, discover.LIMIT_PER_GROUP)

    if args.mock:
        client = FakeClient()
    else:
        keys = load_keys()
        if not keys:
            print("Thiếu GEMINI_API_KEY hoặc GEMINI_API_KEYS")
            return 1
        client = RotatingClient(keys, args.model)
        print(f"Đã nạp {len(keys)} khóa, model {client.model}", flush=True)

    state: dict = {}
    rounds = 0
    while not STOP:
        rounds += 1
        state["quota"] = False
        added = run_round(client, names, data_dir, limit, state, args)
        print(f"=== Vòng {rounds}: thêm {added} mục ===", flush=True)
        if args.once or (args.max_rounds and rounds >= args.max_rounds) or STOP:
            break
        if state.get("quota") and isinstance(client, RotatingClient):
            sleep_until(client.earliest_ready() + 5, "Hết hạn mức")
        else:
            sleep_until(time.time() + args.round_pause, "Nghỉ giữa vòng")
    print("Đã dừng.", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
