"""Agent cập nhật dữ liệu lịch sử.

Nguyên tắc: không ghi một ô nếu chưa có nguồn xác thực và chưa qua kiểm duyệt.
"""
import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl

import config
import findings
import prompts
import retriever
import validator
from llm import FakeClient, GeminiClient, QuotaExhausted, ServiceError, parse_json_response

# Cột mô tả và cột cần kiểm chứng trong các nhóm

ABBR_NORMALIZE = [
    (r"\bTP\.\s?HCM\b", "Thành phố Hồ Chí Minh"),
    (r"\bTPHCM\b", "Thành phố Hồ Chí Minh"),
    (r"\bBR-VT\b", "Bà Rịa - Vũng Tàu"),
    (r"\bUBND\b", "Ủy ban nhân dân"),
    (r"\bHĐND\b", "Hội đồng nhân dân"),
    (r"\bv\.v\.", "vân vân"),
    (r"\bTP\.", "Thành phố"),
]


@dataclass
class Target:
    source: str
    group: str
    file: Path
    sheet_name: str
    row: int
    name: str
    column: str
    col_index: int
    current: str
    allowed_forms: list[str] = field(default_factory=list)


@dataclass
class Entry:
    source: str
    name: str
    column: str
    old: str
    new: str | None
    status: str
    reasons: list[str] = field(default_factory=list)
    url: str = ""


# ---------- Đọc Excel ----------

def find_header(ws, marker: str):
    for r in range(1, min(ws.max_row, 30) + 1):
        if str(ws.cell(r, 1).value or "").strip() == marker:
            headers = {}
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if v is not None and str(v).strip():
                    headers[str(v).strip()] = c
            return r, headers
    return None, {}


def open_sheet(path: Path, sheet: str | None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.active
    return wb, ws


def match_header(headers: dict, wanted: str) -> str | None:
    """Khớp tiêu đề: chính xác trước, sau đó theo tiền tố không phân biệt hoa thường."""
    if wanted in headers:
        return wanted
    lw = wanted.lower()
    for h in headers:
        if h.lower().startswith(lw):
            return h
    return None


def canonical_target(header: str) -> str | None:
    """Trả về tên chuẩn của cột cần kiểm chứng, hoặc None nếu không phải cột mục tiêu."""
    lh = header.lower()
    for canon, prefixes in config.TARGET_PREFIXES.items():
        if any(lh.startswith(p.lower()) for p in prefixes):
            return canon
    for canon in config.DESCRIPTION_RULES:
        if lh.startswith(canon.lower()):
            return canon
    return None


def list_targets(source_key: str, data_dir: Path) -> list[Target]:
    info = config.SOURCES[source_key]
    path = data_dir / info["file"]
    wb, ws = open_sheet(path, info["sheet"])
    header_row, headers = find_header(ws, info["header_marker"])
    if not header_row:
        raise RuntimeError(f"Không tìm thấy hàng tiêu đề trong {path.name}")
    name_header = match_header(headers, info["name_col"])
    if not name_header:
        raise RuntimeError(f"Không tìm thấy cột tên '{info['name_col']}' trong {path.name}")
    name_col = headers[name_header]
    ticket_header = next((h for h in headers if canonical_target(h) == "Hình thức vé"), None)
    forms = _ticket_forms(ws, header_row, headers[ticket_header]) if ticket_header else []
    targets = []
    for r in range(header_row + 1, ws.max_row + 1):
        name = ws.cell(r, name_col).value
        if not name or not str(name).strip():
            continue
        for h, c in headers.items():
            if h in config.PROTECTED_COLUMNS or h == name_header:
                continue
            canon = canonical_target(h)
            if canon is None:
                continue
            targets.append(Target(
                source=source_key, group=info["prompt_key"], file=path,
                sheet_name=ws.title, row=r, name=str(name).strip(),
                column=canon, col_index=c,
                current=str(ws.cell(r, c).value or ""),
                allowed_forms=forms if canon == "Hình thức vé" else [],
            ))
    wb.close()
    return targets


def _ticket_forms(ws, header_row: int, col: int) -> list[str]:
    vals = {str(ws.cell(r, col).value).strip() for r in range(header_row + 1, ws.max_row + 1)
            if ws.cell(r, col).value and str(ws.cell(r, col).value).strip()}
    return sorted(vals)


# ---------- Ghi an toàn ----------

def safe_write_cells(path: Path, edits: list[tuple[str, int, int, str]], out_dir: Path | None):
    """Ghi các ô qua tệp tạm rồi đổi tên, không để tệp hỏng nếu bị ngắt."""
    target = (out_dir or path.parent) / path.name
    target.parent.mkdir(parents=True, exist_ok=True)
    source = path if not target.exists() else target
    wb = openpyxl.load_workbook(source)
    for sheet_name, row, col, value in edits:
        wb[sheet_name].cell(row, col).value = value
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=target.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, target)
    finally:
        wb.close()
        if os.path.exists(tmp):
            os.remove(tmp)


# ---------- Tra cứu và đề xuất ----------

def _grounding_urls(raw: dict | None) -> list[str]:
    if not raw:
        return []
    found = re.findall(r"https?://[^\s\"']+", json.dumps(raw, ensure_ascii=False))
    return list(dict.fromkeys(found))


def propose(client, backend: str, group: str, t: Target):
    """Trả về (đề xuất dict, source_info, backend thực tế đã dùng)."""
    prompt = prompts.build_prompt(group, name=t.name, column=t.column,
                                  current=t.current, allowed_forms=t.allowed_forms)
    if backend == "gemini_grounding":
        resp = client.generate(prompt, system=prompts.SYSTEM, grounding=True)
        data = parse_json_response(resp.text) or {}
        urls = _grounding_urls(resp.raw)
        return data, {"urls": urls}, backend

    docs = retriever.gather(f"{t.name} {t.column} lịch sử")
    if not docs:
        return {"status": "no_change"}, None, backend
    context = "\n\n".join(f"[Nguồn: {d.url}]\n{d.text}" for d in docs)
    resp = client.generate(f"{prompt}\n\nTài liệu nguồn:\n{context}", system=prompts.SYSTEM)
    data = parse_json_response(resp.text) or {}
    quote = data.get("quote")
    doc = retriever.quote_in_documents(quote, docs)
    source_info = {"quote": quote, "page_text": doc.text if doc else "", "url": doc.url if doc else ""}
    return data, source_info, backend


def fix_format(client, value: str, reasons: list[str]) -> str | None:
    prompt = prompts.FORMAT_FIX.format(reasons="; ".join(reasons), value=value,
                                       OUTPUT_SCHEMA=prompts.OUTPUT_SCHEMA)
    resp = client.generate(prompt, system=prompts.SYSTEM)
    data = parse_json_response(resp.text) or {}
    return data.get("value")


# ---------- Vòng lặp chính ----------

def process_target(client, backend: str, t: Target, valid_units: set[str]):
    data, source_info, used = propose(client, backend, t.group, t)
    if data.get("status") != "updated" or not data.get("value"):
        return Entry(t.source, t.name, t.column, t.current, None,
                     "Giữ nguyên (chưa có nguồn xác thực)"), used

    value = str(data["value"]).strip()
    is_addr = t.column == "Địa chỉ"
    is_ticket = t.column == "Hình thức vé"
    kwargs = dict(valid_units=valid_units, allowed_ticket_forms=set(t.allowed_forms),
                  backend=used, source_info=source_info,
                  is_ticket_form=is_ticket, is_address=is_addr)
    res = validator.validate_value(t.column, value, **kwargs)
    if not res.ok and res.needs_format_fix:
        fixed = fix_format(client, value, res.reasons)
        if fixed:
            value = str(fixed).strip()
            res = validator.validate_value(t.column, value, **kwargs)
    if not res.ok:
        return Entry(t.source, t.name, t.column, t.current, None,
                     "Giữ nguyên (đề xuất không đạt kiểm duyệt)", res.reasons), used

    url = (source_info or {}).get("url") or ", ".join((source_info or {}).get("urls", [])[:2])
    return Entry(t.source, t.name, t.column, t.current, value,
                 "Đã cập nhật (có nguồn xác thực)", [], url), used


def load_progress() -> dict:
    if config.PROGRESS_PATH.exists():
        return json.loads(config.PROGRESS_PATH.read_text(encoding="utf-8"))
    return {}


def save_progress(p: dict):
    config.LOGS_DIR.mkdir(parents=True, exist_ok=True)
    config.PROGRESS_PATH.write_text(json.dumps(p, ensure_ascii=False, indent=2), encoding="utf-8")


def pick_batch(targets: list[Target], start: int, size: int):
    if not targets:
        return [], 0
    rows = sorted({t.row for t in targets})
    start_idx = next((i for i, r in enumerate(rows) if r >= start), 0)
    chosen_rows = [rows[(start_idx + i) % len(rows)] for i in range(min(size, len(rows)))]
    batch = [t for t in targets if t.row in chosen_rows]
    next_start = chosen_rows[-1] + 1
    return batch, next_start


def write_report(entries: list[Entry], meta: dict, out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    lines = [f"# Báo cáo cập nhật dữ liệu lịch sử", "",
             f"- Thời điểm: {datetime.now():%Y-%m-%d %H:%M}",
             f"- Model: {meta.get('model')}",
             f"- Backend: {meta.get('backend')}",
             f"- Chế độ: {meta.get('mode')}", "",
             "## Tổng quan", "",
             "| Nguồn | Đã cập nhật | Giữ nguyên |", "|---|---|---|"]
    by_src: dict[str, list[Entry]] = {}
    for e in entries:
        by_src.setdefault(e.source, []).append(e)
    for src, es in by_src.items():
        up = sum(1 for e in es if e.new is not None)
        lines.append(f"| {src} | {up} | {len(es) - up} |")
    lines += ["", "## Chi tiết", ""]
    for e in entries:
        lines.append(f"### {e.name} / {e.column}")
        lines.append(f"- Trạng thái: {e.status}")
        lines.append(f"- Giá trị cũ: {e.old or '(trống)'}")
        if e.new is not None:
            lines.append(f"- Giá trị mới: {e.new}")
        if e.url:
            lines.append(f"- Nguồn: {e.url}")
        for r in e.reasons:
            lines.append(f"- Lý do: {r}")
        lines.append("")
    out_path.write_text("\n".join(lines), encoding="utf-8")


def run(args) -> int:
    data_dir = Path(args.data_dir) if args.data_dir else config.DATA_DIR
    out_dir = Path(args.out_dir) if args.out_dir else None
    mock = args.mock
    dry = args.dry_run or mock
    if mock:
        out_dir = Path("out_mock")
        report_path = out_dir / "update_report.md"
        progress_path = None
    else:
        report_path = config.REPORT_PATH
        progress_path = config.PROGRESS_PATH

    groups = list(config.SOURCES) if args.sheet in (None, "all") else [args.sheet]
    groups = [g for g in groups if g in config.SOURCES]
    valid_units = validator.load_valid_units(config.REFERENCE_DIR / "phuong_xa_sau_sap_nhap.csv")

    client = FakeClient() if mock else GeminiClient(model=args.model)
    backend = args.backend if args.backend != "auto" else "gemini_grounding"
    progress = {} if mock else load_progress()
    entries: list[Entry] = []
    stopped_reason = None

    try:
        for src in groups:
            if not (data_dir / config.SOURCES[src]["file"]).exists():
                print(f"[{src}] bỏ qua: chưa có tệp {config.SOURCES[src]['file']}")
                continue
            targets = list_targets(src, data_dir)
            start = progress.get(src, {}).get("next_row", 0)
            batch, next_start = pick_batch(targets, start, args.limit or config.BATCH_SIZE)
            print(f"[{src}] {len(batch)} ô trong lượt này")
            for t in batch:
                try:
                    entry, used = process_target(client, backend, t, valid_units)
                except QuotaExhausted as exc:
                    stopped_reason = f"Hết hạn mức API: {exc}"
                    raise
                except ServiceError as exc:
                    if "RESOURCE_EXHAUSTED" in str(exc):
                        stopped_reason = f"Hết hạn mức API (RESOURCE_EXHAUSTED): {exc}"
                        raise QuotaExhausted(str(exc)) from exc
                    entry = Entry(t.source, t.name, t.column, t.current, None,
                                  "Giữ nguyên (lỗi khi gọi dịch vụ)", [str(exc)])
                    used = backend
                if backend == "gemini_grounding" and used == "ddgs":
                    backend = "ddgs"
                entries.append(entry)
                if entry.new is not None and not dry:
                    safe_write_cells(t.file, [(t.sheet_name, t.row, t.col_index, entry.new)], out_dir)
                    findings.record_cell_updates([entry])
            if not (mock or dry):
                progress[src] = {"next_row": next_start}
                save_progress(progress)
    except QuotaExhausted as exc:
        stopped_reason = stopped_reason or f"Hết hạn mức API: {exc}"
        print(f"DỪNG: {stopped_reason}")
    finally:
        meta = {"model": client.model, "backend": backend,
                "mode": "mock" if mock else ("dry-run" if dry else "thật")}
        write_report(entries, meta, report_path)
        print(f"Báo cáo: {report_path}")
    return 0


# ---------- Audit và normalize (không gọi API) ----------

def audit(args) -> int:
    data_dir = Path(args.data_dir) if args.data_dir else config.DATA_DIR
    valid = validator.load_valid_units()
    issues: list[str] = []
    for src in config.SOURCES:
        try:
            targets = list_targets(src, data_dir)
        except Exception as exc:  # noqa: BLE001
            issues.append(f"- {src}: lỗi đọc ({exc})")
            continue
        for t in targets:
            if validator.check_abbreviations(t.current):
                issues.append(f"- {src} dòng {t.row} [{t.column}] {t.name}: có viết tắt")
            if t.column in config.DESCRIPTION_RULES and t.current:
                if validator.count_words(t.current) < config.DESCRIPTION_MIN_WORDS:
                    issues.append(f"- {src} dòng {t.row} [{t.column}] {t.name}: quá ngắn")
            if t.column == "Địa chỉ" and t.current and validator.check_address(t.current, valid):
                issues.append(f"- {src} dòng {t.row} [{t.column}] {t.name}: địa chỉ chưa khớp")
    config.LOGS_DIR.mkdir(parents=True, exist_ok=True)
    body = ["# Báo cáo rà soát dữ liệu", "", f"Tổng số vấn đề: {len(issues)}", ""] + issues
    config.AUDIT_REPORT_PATH.write_text("\n".join(body), encoding="utf-8")
    print(f"Đã rà soát: {len(issues)} vấn đề. Xem {config.AUDIT_REPORT_PATH}")
    return 0


def normalize(args) -> int:
    data_dir = Path(args.data_dir) if args.data_dir else config.DATA_DIR
    total = 0
    for src in config.SOURCES:
        info = config.SOURCES[src]
        path = data_dir / info["file"]
        if not path.exists():
            continue
        wb, ws = open_sheet(path, info["sheet"])
        _, headers = find_header(ws, info["header_marker"])
        edits = []
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                new = cell.value
                for pat, rep in ABBR_NORMALIZE:
                    new = re.sub(pat, rep, new)
                if new != cell.value:
                    edits.append((ws.title, cell.row, cell.column, new))
        total += len(edits)
        if edits and not args.dry_run:
            wb.close()
            safe_write_cells(path, edits, None)
        else:
            wb.close()
        print(f"{info['file']}: {len(edits)} ô {'sẽ đổi' if args.dry_run else 'đã đổi'}")
    print(f"Tổng: {total} ô")
    return 0


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Agent cập nhật dữ liệu lịch sử")
    p.add_argument("--audit", action="store_true", help="Rà soát, không gọi API, không sửa tệp")
    p.add_argument("--normalize", action="store_true", help="Thay viết tắt không mơ hồ, không gọi API")
    p.add_argument("--mock", action="store_true", help="Giả lập toàn bộ quy trình, ghi vào out_mock/")
    p.add_argument("--dry-run", action="store_true", help="Chỉ tạo báo cáo, không ghi tệp")
    p.add_argument("--sheet", default="all", help="Nhóm cần chạy hoặc 'all'")
    p.add_argument("--limit", type=int, default=None, help="Số dòng tối đa mỗi nguồn")
    p.add_argument("--backend", default=config.SEARCH_BACKEND,
                   choices=["auto", "gemini_grounding", "ddgs"])
    p.add_argument("--model", default=None)
    p.add_argument("--data-dir", default=None)
    p.add_argument("--out-dir", default=None)
    args = p.parse_args(argv)

    if args.audit:
        return audit(args)
    if args.normalize:
        return normalize(args)
    return run(args)


if __name__ == "__main__":
    sys.exit(main())
