"""Khám phá mục mới cho sáu nhóm dữ liệu và ghi vào Excel sau kiểm duyệt.

Luồng: tìm kiếm theo khu vực -> đọc trang tin cậy -> model liệt kê mục kèm đoạn trích
-> loại trùng với dữ liệu đã có -> kiểm duyệt từng cột -> sao lưu -> thêm dòng -> nhật ký.

Giới hạn mặc định 25 dòng mới mỗi nhóm mỗi lượt. Dry-run chỉ ghi nhật ký, không sửa Excel.
"""
import argparse
import copy
import os
import re
import shutil
import sys
import tempfile
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl

import config
import findings
import prompts
import retriever
import validator
from agent import find_header, match_header
from llm import FakeClient, GeminiClient, QuotaExhausted, ServiceError, parse_json_response

LIMIT_PER_GROUP = 25
BACKUP_DIR = config.BACKUP_DIR
DISCOVERY_LOG = config.LOGS_DIR / "discovery_log.md"

REGIONS = ["Thành phố Hồ Chí Minh", "Bình Dương", "Bà Rịa - Vũng Tàu"]

# Loại cột: text (chỉ kiểm tra hình thức), desc (kiểm tra số câu và số từ),
# address (phải chứa phường xã sau sáp nhập), ticket (phải khớp giá trị đã có).


@dataclass
class Field:
    key: str
    header: str
    kind: str = "text"
    required: bool = True


@dataclass
class Group:
    name: str
    file: str
    entity: str
    fields: list
    queries: list
    region_sheets: dict = field(default_factory=dict)  # khu vực -> tên sheet ghi dữ liệu


GROUPS = {
    "nhan_vat": Group(
        name="Nhân vật", file="nhan_vat.xlsx", entity="nhân vật lịch sử",
        fields=[
            Field("name", "Tên nhân vật lịch sử"),
            Field("years", "Năm sinh - Năm mất"),
            Field("origin", "Quê quán"),
            Field("role", "Vai trò khái quát"),
            Field("biography", "Tiểu sử", "desc"),
        ],
        queries=["nhân vật lịch sử cách mạng tiêu biểu {r} tiểu sử",
                 "anh hùng liệt sĩ quê {r} tiểu sử",
                 "danh nhân lịch sử {r} tiểu sử"],
    ),
    "dia_danh": Group(
        name="Địa danh", file="dia_danh.xlsx", entity="di tích hoặc địa danh lịch sử",
        fields=[
            Field("name", "Tên địa danh đầy đủ"),
            Field("category", "Phân loại / Cấp xếp hạng"),
            Field("address", "Địa chỉ sau sáp nhập", "address"),
            Field("history", "Lịch sử hình thành", "desc"),
            Field("ticket", "Hình thức Vé tham quan", "ticket"),
        ],
        queries=["di tích lịch sử {r} xếp hạng cấp tỉnh thành",
                 "di tích quốc gia {r} lịch sử hình thành",
                 "địa điểm lịch sử cách mạng {r}"],
        region_sheets={
            "Bình Dương": "4_Tron_Bo_66_DT_Binh_Duong",
            "Bà Rịa - Vũng Tàu": "5_Tron_Bo_49_DT_BR_VT",
            "Thành phố Hồ Chí Minh": "6_Tron_Bo_219_DT_TPHCM_Cu",
        },
    ),
    "ve": Group(
        name="Vé", file="ve.xlsx", entity="điểm tham quan lịch sử có bán vé",
        fields=[
            Field("name", "Tên địa danh đầy đủ"),
            Field("category", "Phân loại / Cấp xếp hạng"),
            Field("address", "Địa chỉ sau sáp nhập", "address"),
            Field("history", "Lịch sử hình thành", "desc"),
            Field("ticket", "Hình thức Vé tham quan", "ticket"),
        ],
        queries=["điểm tham quan lịch sử {r} giá vé",
                 "di tích {r} có bán vé tham quan"],
    ),
    "tran_chien": Group(
        name="Trận chiến", file="tran_chien.xlsx", entity="trận đánh hoặc chiến dịch lịch sử",
        fields=[
            Field("name", "Tên trận chiến"),
            Field("time", "Thời gian diễn ra"),
            Field("place", "Địa điểm diễn ra"),
            Field("intro", "Giới thiệu khái quát", "desc"),
        ],
        queries=["trận đánh tiêu biểu {r} lịch sử",
                 "chiến dịch chiến thắng {r} thời kháng chiến"],
    ),
    "su_kien": Group(
        name="Sự kiện", file="su_kien.xlsx", entity="lễ kỷ niệm hoặc sự kiện lịch sử định kỳ",
        fields=[
            Field("name", "Tên sự kiện kỷ niệm"),
            Field("host", "Di tích lịch sử tổ chức"),
            Field("time", "Thời gian tổ chức"),
            Field("address", "Địa điểm sau sáp nhập", "address"),
        ],
        queries=["lễ kỷ niệm lịch sử {r} hằng năm",
                 "ngày kỷ niệm sự kiện lịch sử {r} tổ chức tại di tích"],
    ),
    "ban_do": Group(
        name="Tên đường", file="ban_do.xlsx", entity="con đường có tên gắn với lịch sử",
        fields=[
            Field("name", "Tên con đường lịch sử"),
            Field("category", "Phân loại tên đường"),
            Field("location", "Vị trí / Tuyến đường"),
            Field("district", "Phân vùng khu vực"),
        ],
        queries=["đường phố lịch sử {r} tên đường đặt theo nhân vật",
                 "tên đường đặt theo danh nhân {r}"],
    ),
}

FIELD_KEY_COLUMN = {"desc": None, "address": "Địa chỉ", "ticket": "Hình thức vé"}


def normalize_name(s: str) -> str:
    """So trùng tên: bỏ phần trong ngoặc, bỏ dấu, hạ chữ thường, gộp khoảng trắng."""
    s = re.sub(r"\(.*?\)", " ", s or "")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    return re.sub(r"\s+", " ", s).strip().lower()


def desc_column(f: Field) -> str:
    """Tên cột chuẩn để áp dụng quy tắc mô tả: chính là tiêu đề cột."""
    return f.header


def load_workbook_info(path: Path, group: Group):
    wb = openpyxl.load_workbook(path)
    name_field = group.fields[0]
    known: set[str] = set()
    for ws in wb.worksheets:
        hr, headers = find_header(ws, config.HEADER_MARKER)
        if not hr:
            continue
        nh = match_header(headers, name_field.header)
        if not nh:
            continue
        for r in range(hr + 1, ws.max_row + 1):
            v = ws.cell(r, headers[nh]).value
            if v and str(v).strip():
                known.add(normalize_name(str(v)))
    return wb, known


def ticket_values(wb, group: Group) -> set[str]:
    ticket_f = next((f for f in group.fields if f.kind == "ticket"), None)
    if not ticket_f:
        return set()
    vals = set()
    for ws in wb.worksheets:
        hr, headers = find_header(ws, config.HEADER_MARKER)
        if not hr:
            continue
        h = match_header(headers, ticket_f.header)
        if not h:
            continue
        for r in range(hr + 1, ws.max_row + 1):
            v = ws.cell(r, headers[h]).value
            if v and str(v).strip():
                vals.add(str(v).strip())
    return vals


def validate_item(item: dict, group: Group, doc, known: set[str],
                  allowed_tickets: set[str], valid_units: set[str]) -> list[str]:
    """Trả về lý do loại. Danh sách rỗng nghĩa là hợp lệ."""
    name_f = group.fields[0]
    name = (item.get(name_f.key) or "").strip()
    if not name:
        return ["thiếu tên"]
    if normalize_name(name) in known:
        return [f"đã có trong dữ liệu: {name}"]

    source = {"quote": item.get("quote"), "page_text": doc.text, "url": doc.url}
    reasons: list[str] = []
    for f in group.fields:
        val = (item.get(f.key) or "").strip()
        if not val:
            if f.required:
                reasons.append(f"thiếu {f.header}")
            continue
        reasons += validator.check_placeholder(val)
        if f.kind == "desc":
            res = validator.validate_value(
                desc_column(f), val, valid_units=valid_units,
                allowed_ticket_forms=allowed_tickets, backend="ddgs", source_info=source)
        elif f.kind == "address":
            res = validator.validate_value(
                "Địa chỉ", val, valid_units=valid_units,
                allowed_ticket_forms=allowed_tickets, backend="ddgs",
                source_info=source, is_address=True)
        elif f.kind == "ticket":
            res = validator.validate_value(
                "Hình thức vé", val, valid_units=valid_units,
                allowed_ticket_forms=allowed_tickets, backend="ddgs",
                source_info=source, is_ticket_form=True)
        else:
            res = validator.validate_value(
                f.key, val, valid_units=valid_units,
                allowed_ticket_forms=allowed_tickets, backend="ddgs", source_info=source)
        if not res.ok:
            reasons += res.reasons
    return reasons


def backup_file(path: Path) -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    dest = BACKUP_DIR / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}"
    shutil.copy2(path, dest)
    return dest


def _sheet_for(group: Group, sheetnames: list[str], region: str) -> str:
    name = group.region_sheets.get(region)
    if name and name in sheetnames:
        return name
    return sheetnames[0]


def append_rows(path: Path, group: Group, accepted: list[dict]):
    """Thêm dòng mới vào cuối từng sheet đích, sao chép định dạng từ dòng cuối."""
    if not accepted:
        return
    wb = openpyxl.load_workbook(path)
    for sheet_name in dict.fromkeys(item["_sheet"] for item in accepted):
        ws = wb[sheet_name]
        hr, headers = find_header(ws, config.HEADER_MARKER)
        if not hr:
            raise RuntimeError(f"{path.name}/{sheet_name}: không tìm thấy hàng tiêu đề")
        num_col = headers[match_header(headers, config.HEADER_MARKER)]
        cols = {}
        for f in group.fields:
            h = match_header(headers, f.header)
            if not h:
                raise RuntimeError(f"{path.name}/{sheet_name}: thiếu cột '{f.header}'")
            cols[f.key] = headers[h]
        name_col = cols[group.fields[0].key]
        last = hr
        for r in range(hr + 1, ws.max_row + 1):
            v = ws.cell(r, name_col).value
            if v and str(v).strip():
                last = r
        num = 0
        for r in range(hr + 1, ws.max_row + 1):
            m = re.search(r"\d+", str(ws.cell(r, num_col).value or ""))
            if m:
                num = max(num, int(m.group(0)))
        sample = str(ws.cell(last, num_col).value or "")
        width = max(len(re.findall(r"\d", sample)), 1) if re.search(r"\d", sample) else 3
        width_of = lambda n: f"{n:0{width}d}"  # noqa: E731

        rows = [i for i in accepted if i["_sheet"] == sheet_name]
        for offset, item in enumerate(rows, start=1):
            r = last + offset
            num += 1
            for c in range(1, ws.max_column + 1):
                ws.cell(r, c)._style = copy.copy(ws.cell(last, c)._style)
            ws.cell(r, num_col).value = width_of(num)
            for f in group.fields:
                ws.cell(r, cols[f.key]).value = (item.get(f.key) or "").strip()

    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    try:
        wb.save(tmp)
        os.replace(tmp, path)
    finally:
        wb.close()
        if os.path.exists(tmp):
            os.remove(tmp)


def extraction_prompt(group: Group, region: str) -> str:
    keys = ", ".join(f'"{f.key}"' for f in group.fields)
    lines = []
    for f in group.fields:
        lines.append(f"- {f.key}: {f.header}")
    body = "\n".join(lines)
    return (
        f"Từ tài liệu dưới đây, liệt kê các {group.entity} thuộc khu vực {region} "
        f"có thông tin rõ ràng trong tài liệu. Với mỗi mục điền các trường:\n{body}\n"
        "- quote: đoạn nguyên văn dưới 40 từ, sao chép đúng từ tài liệu, chứng minh mục này.\n"
        "Mô tả dài (trường có 'Lịch sử', 'Tiểu sử', 'Giới thiệu') phải 3 đến 5 câu, khoảng 80 đến 150 từ, "
        "không viết tắt, không markdown. Chỉ dùng thông tin trong tài liệu, không bịa.\n"
        f"Trả về một JSON duy nhất dạng {{\"items\": [{{{keys}, \"quote\": \"\"}}]}}. "
        "Nếu không có mục phù hợp, trả {\"items\": []}."
    )


def discover_group(client, group: Group, data_dir: Path, limit: int, dry_run: bool) -> list[dict]:
    path = data_dir / group.file
    wb, known = load_workbook_info(path, group)
    allowed = ticket_values(wb, group)
    sheetnames = list(wb.sheetnames)
    valid_units = validator.load_valid_units()
    wb.close()

    accepted: list[dict] = []
    entries: list[dict] = []
    seen_urls: set[str] = set()
    offline = isinstance(client, FakeClient)

    try:
        for region in REGIONS:
            for template in group.queries:
                if len(accepted) >= limit or offline:
                    break
                query = template.format(r=region)
                for doc in retriever.gather(query, max_docs=3):
                    if doc.url in seen_urls or len(accepted) >= limit:
                        continue
                    seen_urls.add(doc.url)
                    prompt = f"{extraction_prompt(group, region)}\n\nTài liệu:\n{doc.text}"
                    resp = client.generate(prompt, system=prompts.SYSTEM)
                    data = parse_json_response(resp.text) or {}
                    for item in data.get("items", []):
                        if len(accepted) >= limit:
                            break
                        reasons = validate_item(item, group, doc, known, allowed, valid_units)
                        label = (item.get(group.fields[0].key) or "").strip() or "(không tên)"
                        if reasons:
                            entries.append({"status": "bị loại", "name": label,
                                            "url": doc.url, "reasons": reasons})
                            continue
                        item["_sheet"] = _sheet_for(group, sheetnames, region)
                        item["_url"] = doc.url
                        accepted.append(item)
                        known.add(normalize_name(label))
                        entries.append({"status": "added", "name": label, "url": doc.url})
    except QuotaExhausted as exc:
        entries.append({"status": "dừng", "name": "-", "reasons": [f"Hết hạn mức API: {exc}"]})
    except ServiceError as exc:
        entries.append({"status": "dừng", "name": "-", "reasons": [f"Lỗi dịch vụ: {exc}"]})

    if not dry_run:
        if accepted:
            backup = backup_file(path)
            append_rows(path, group, accepted)
            entries.append({"status": "sao lưu", "name": backup.name, "reasons": []})
        # Sổ quản trị riêng (private/phat_hien.xlsx): mọi mục đã ghi, kèm nguồn và đoạn trích, cùng các mục bị loại
        findings.record_new_rows(group.name, [(f.key, f.header) for f in group.fields], accepted)
        findings.record_rejected(group.name, [e for e in entries if e["status"] == "bị loại"])
    return entries


def log_entries(group_name: str, entries: list[dict], meta: dict):
    config.LOGS_DIR.mkdir(parents=True, exist_ok=True)
    added = sum(1 for e in entries if e["status"] == "added")
    lines = [f"## {group_name} - {datetime.now():%Y-%m-%d %H:%M} ({meta['mode']})", "",
             f"- Model: {meta['model']}", f"- Số dòng mới: {added}", ""]
    for e in entries:
        lines.append(f"- [{e['status']}] {e['name']}: {e.get('url', '')}")
        for r in e.get("reasons", []):
            lines.append(f"  - Lý do: {r}")
    lines.append("")
    with open(DISCOVERY_LOG, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Khám phá mục mới cho các nhóm dữ liệu")
    p.add_argument("--group", default="all", help="all hoặc một trong: " + ", ".join(GROUPS))
    p.add_argument("--limit", type=int, default=LIMIT_PER_GROUP)
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--mock", action="store_true", help="Client giả, không gọi API và không tìm kiếm")
    p.add_argument("--data-dir", default=None)
    p.add_argument("--model", default=None)
    args = p.parse_args(argv)

    if args.group != "all" and args.group not in GROUPS:
        print(f"Nhóm không hợp lệ: {args.group}")
        return 1
    data_dir = Path(args.data_dir) if args.data_dir else config.DATA_DIR
    client = FakeClient() if args.mock else GeminiClient(model=args.model)
    mode = "dry-run" if args.dry_run else ("mock" if args.mock else "thật")
    limit = min(args.limit, LIMIT_PER_GROUP)

    names = list(GROUPS) if args.group == "all" else [args.group]
    for key in names:
        group = GROUPS[key]
        if not (data_dir / group.file).exists():
            print(f"[{group.name}] bỏ qua: chưa có {group.file}")
            continue
        entries = discover_group(client, group, data_dir, limit, args.dry_run or args.mock)
        added = sum(1 for e in entries if e["status"] == "added")
        log_entries(group.name, entries, {"model": client.model, "mode": mode})
        print(f"[{group.name}] thêm {added} mục mới ({mode})")
    print(f"Nhật ký: {DISCOVERY_LOG}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
