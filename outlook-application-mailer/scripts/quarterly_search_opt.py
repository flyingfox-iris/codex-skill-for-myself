#!/usr/bin/env python3
"""搜索优化季度批量申请工作流.

数据源:
  - 飞书 {FEISHU_SHEET_ID_B}「申请记录」：记录上次申请日期，用于判断是否已满 3 个月
  - 飞书 {FEISHU_SHEET_ID_A}「关键字需求」：累计搜索词需求，季度申请时统一换成新的起止日期
  - 本机 Outlook：生成发给Contact-03的草稿，并附固定格式的 .xls 导入表

安全规则:
  - 默认只预览，不发送
  - --mode draft 只保存草稿，用户自己点发送
  - --mode send 必须显式 --confirm 且无 warnings
"""
from __future__ import annotations

import argparse
import csv
import html
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import OrderedDict, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

from outlook_app_mail import (
    DEFAULT_SIGNATURE_HTML,
    SIGNATURES_DIR,
    append_signature,
    exchange_user_smtp,
    get_folder,
    get_ns,
    get_outlook,
    load_signature,
    prop,
    subject_hits,
    strip_fwd_prefix,
)

WIKI_URL = "https://feishu.example.com/wiki/{FEISHU_WIKI_NODE_TOKEN_B}"
SPREADSHEET_TOKEN = "{FEISHU_SPREADSHEET_TOKEN_B}"
REQUIREMENTS_SHEET_ID = "{FEISHU_SHEET_ID_A}"
RECORDS_SHEET_ID = "{FEISHU_SHEET_ID_B}"
REQUIREMENTS_RANGE = "A69:J300"
RECORDS_RANGE = "A1:B300"
TO = ["Contact-03 <user-03@example.com>"]
CC = [
    "Contact-19 <user-19@example.com>",
    "Contact-16 <user-16@example.com>",
    "user-13@example.com",
    "user-15@example.com",
    "user-09@example.com",
]
DEFAULT_SUBJECT = "移动搜索词优化申请"
ATTACHMENT_NAME = "搜索词和联想词导入模板-移动端.xls"
HEADERS = ["词", "设备类型", "应用类型", "应用包名", "应用名称", "内容顺序", "开始时间", "结束时间"]
SOURCE_HEADER_KEYWORDS = {"关键词", "词"}
ROW_PREFIX_RE = re.compile(r"^\[row=(\d+)\]\s?(.*)$")
REPLY_PREFIX_RE = re.compile(r"^\s*(回复|答复|回覆|Re|RE|Re\d+|Fw|FW|Fwd|FWD)\s*[:：]", re.I)


def add_months(d: date, months: int) -> date:
    month0 = d.month - 1 + months
    year = d.year + month0 // 12
    month = month0 % 12 + 1
    day = min(d.day, __import__("calendar").monthrange(year, month)[1])
    return date(year, month, day)


def parse_date(value: Any) -> date | None:
    raw = str(value or "").strip()
    if not raw:
        return None
    try:
        num = float(raw)
        if 20000 <= num <= 80000:
            return date(1899, 12, 30) + timedelta(days=int(num))
    except ValueError:
        pass
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d", "%Y年%m月%d日", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    return None


def fmt_date(d: date) -> str:
    return f"{d.year}/{d.month}/{d.day}"


def lark_cli_path() -> str:
    for name in ("lark-cli", "lark-cli.cmd", "lark-cli.exe"):
        found = shutil.which(name)
        if found:
            return found
    raise SystemExit("未找到 lark-cli，请先安装并登录飞书：npm i -g @larksuite/cli")


def fetch_lark_csv(sheet_id: str, cell_range: str, skip_hidden: bool = False) -> str:
    cmd = [
        lark_cli_path(), "sheets", "+csv-get",
        "--spreadsheet-token", SPREADSHEET_TOKEN,
        "--sheet-id", sheet_id,
        "--range", cell_range,
        "--format", "csv",
    ]
    if skip_hidden:
        cmd.append("--skip-hidden")
    try:
        cp = subprocess.run(
            cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90
        )
    except subprocess.TimeoutExpired as exc:
        raise SystemExit(f"读取飞书表格超时：{sheet_id} {cell_range}") from exc
    if cp.returncode != 0:
        raise SystemExit(f"lark-cli 读取失败（{cp.returncode}）：{cp.stderr or cp.stdout}")
    try:
        payload = json.loads(cp.stdout)
    except json.JSONDecodeError as exc:
        raise SystemExit(f"飞书返回不是 JSON：{cp.stdout[:1000]}") from exc
    if not payload.get("ok"):
        raise SystemExit(f"飞书读取失败：{json.dumps(payload.get('error'), ensure_ascii=False)}")
    return str(payload.get("data", {}).get("annotated_csv", ""))


def parse_annotated_csv(text: str) -> list[tuple[int, list[str]]]:
    rows: list[tuple[int, list[str]]] = []
    for line in text.splitlines():
        match = ROW_PREFIX_RE.match(line)
        if not match:
            continue
        row_number = int(match.group(1))
        values = next(csv.reader([match.group(2)]))
        rows.append((row_number, values))
    return rows


def load_records() -> tuple[list[dict], dict]:
    raw = fetch_lark_csv(RECORDS_SHEET_ID, RECORDS_RANGE)
    rows = parse_annotated_csv(raw)
    records: list[dict] = []
    for row_number, values in rows:
        values = (values + ["", ""])[:2]
        when = parse_date(values[0])
        if when is None:
            continue
        records.append({"row": row_number, "date": when, "status": str(values[1] or "").strip()})
    records.sort(key=lambda item: item["date"])
    last = records[-1] if records else None
    due = add_months(last["date"], 3) if last else date.today()
    return records, {
        "last_application": fmt_date(last["date"]) if last else "",
        "last_status": last["status"] if last else "",
        "due": fmt_date(due),
        "is_due": bool(last and date.today() >= due),
    }


def _as_int(value: Any, default: int, allowed: set[int] | None = None) -> tuple[int, bool]:
    raw = str(value or "").strip()
    if not raw:
        return default, True
    try:
        number = int(float(raw))
    except ValueError:
        return default, False
    if allowed is not None and number not in allowed:
        return default, False
    return number, True


def normalize_requirements(raw: str) -> dict:
    parsed = parse_annotated_csv(raw)
    skipped: list[dict] = []
    duplicate_rows: list[dict] = []
    normalizations: dict[str, int] = defaultdict(int)
    by_key: OrderedDict[tuple, dict] = OrderedDict()
    complete_before_dedupe = 0

    for row_number, values in parsed:
        values = (values + [""] * 10)[:10]
        if not any(str(v or "").strip() for v in values):
            continue
        keyword, device_raw, app_raw, package, app_name, order_raw = [str(v or "").strip() for v in values[:6]]
        if keyword in SOURCE_HEADER_KEYWORDS and package in {"应用包名", "包名"} and app_name in {"应用名称", "应用名"}:
            continue
        if not keyword or not package or not app_name:
            skipped.append({
                "sheet_row": row_number,
                "keyword": keyword,
                "package": package,
                "app_name": app_name,
                "reason": "缺少关键词、应用包名或应用名称",
            })
            continue

        device, device_ok = _as_int(device_raw, 0, {0, 1, 2})
        app_type, app_ok = _as_int(app_raw, 2, {2, 4})
        order, order_ok = _as_int(order_raw, 1, None)
        if not (device_ok and app_ok and order_ok):
            skipped.append({
                "sheet_row": row_number,
                "keyword": keyword,
                "package": package,
                "app_name": app_name,
                "reason": "设备类型/应用类型/内容顺序不是有效数字",
            })
            continue

        complete_before_dedupe += 1
        if not device_raw:
            normalizations["设备类型补默认值0"] += 1
        if not app_raw:
            normalizations["应用类型补默认值2"] += 1
        if not order_raw:
            normalizations["内容顺序补默认值1"] += 1

        clean_package = package.strip()
        if clean_package.startswith("/"):
            clean_package = clean_package.lstrip("/")
            normalizations["应用包名去掉开头斜杠"] += 1

        row = {
            "source_row": row_number,
            "keyword": keyword,
            "device_type": device,
            "app_type": app_type,
            "package": clean_package,
            "app_name": app_name,
            "content_order": order,
        }
        key = (
            keyword.casefold(), device, app_type, clean_package.casefold(),
            app_name.casefold(), order,
        )
        if key in by_key:
            old = by_key[key]
            duplicate_rows.append({
                "kept_sheet_row": old["source_row"],
                "replaced_by_latest_sheet_row": row_number,
                "keyword": keyword,
                "package": clean_package,
                "app_name": app_name,
                "content_order": order,
            })
            normalizations["重复需求合并"] += 1
        by_key[key] = row

    rows = list(by_key.values())
    return {
        "rows": rows,
        "skipped": skipped,
        "duplicate_rows": duplicate_rows,
        "normalizations": dict(normalizations),
        "complete_before_dedupe": complete_before_dedupe,
        "blank_rows": sum(1 for _, v in parsed if not any(str(x or "").strip() for x in v)),
    }


def write_xls(rows: list[dict], start: date, end: date, target: Path) -> None:
    try:
        import xlwt  # type: ignore
    except ImportError as exc:
        raise SystemExit("缺少 xlwt，请先执行：python -m pip install xlwt") from exc

    target.parent.mkdir(parents=True, exist_ok=True)
    book = xlwt.Workbook(encoding="utf-8")
    sheet = book.add_sheet("导入模板")

    header_style = xlwt.easyxf(
        "font: bold on, color white; pattern: pattern solid, fore_colour gray25; "
        "align: horiz center, vert center; borders: left thin, right thin, top thin, bottom thin"
    )
    body_style = xlwt.easyxf(
        "align: vert center; borders: left thin, right thin, top thin, bottom thin"
    )
    center_style = xlwt.easyxf(
        "align: horiz center, vert center; borders: left thin, right thin, top thin, bottom thin"
    )
    date_style = xlwt.XFStyle()
    date_style.num_format_str = "YYYY/M/D"
    date_style.alignment = xlwt.Alignment()
    date_style.alignment.horz = xlwt.Alignment.HORZ_CENTER
    date_style.alignment.vert = xlwt.Alignment.VERT_CENTER
    date_style.borders = xlwt.Borders()
    date_style.borders.left = xlwt.Borders.THIN
    date_style.borders.right = xlwt.Borders.THIN
    date_style.borders.top = xlwt.Borders.THIN
    date_style.borders.bottom = xlwt.Borders.THIN

    for col, title in enumerate(HEADERS):
        sheet.write(0, col, title, header_style)

    for row_index, item in enumerate(rows, start=1):
        values = [
            item["keyword"], item["device_type"], item["app_type"], item["package"],
            item["app_name"], item["content_order"], start, end,
        ]
        for col, value in enumerate(values):
            if col in (1, 2, 5):
                sheet.write(row_index, col, int(value), center_style)
            elif col in (6, 7):
                sheet.write(row_index, col, datetime(value.year, value.month, value.day), date_style)
            else:
                sheet.write(row_index, col, str(value), body_style)

    widths = [18, 10, 10, 42, 28, 10, 14, 14]
    for col, width in enumerate(widths):
        sheet.col(col).width = 256 * width
    sheet.set_panes_frozen(True)
    sheet.set_horz_split_pos(1)

    help_sheet = book.add_sheet("导入字段类型说明")
    notes = [
        "注导入时只用填数字对应值即可",
        "设备类型：  0: 通用\n            1: pad\n            2: phone",
        "开始时间：不填默认为当前时间",
        "结束时间：不填默认为：9999, 9, 9, 9, 9",
        "应用类型：  2: 安卓\n            4: 小游戏",
    ]
    wrap_style = xlwt.easyxf("align: vert top, wrap on")
    for index, note in enumerate(notes):
        help_sheet.write(index, 0, note, wrap_style)
    help_sheet.col(0).width = 256 * 65
    book.add_sheet("Sheet3")
    book.save(str(target))


def build_html_body(rows: list[dict], start: date, end: date, signature: str) -> str:
    table_rows = []
    for item in rows:
        cells = [
            item["keyword"], item["device_type"], item["app_type"], item["package"],
            item["app_name"], item["content_order"], fmt_date(start), fmt_date(end),
        ]
        table_rows.append(
            "<tr>" + "".join(
                f'<td style="border:1px solid #999;padding:4px 6px;vertical-align:middle">{html.escape(str(cell))}</td>'
                for cell in cells
            ) + "</tr>"
        )
    header = "".join(
        f'<th style="border:1px solid #666;padding:5px 6px;background:#d9e2f3;white-space:nowrap">{html.escape(h)}</th>'
        for h in HEADERS
    )
    body = (
        '<html><head><meta charset="utf-8"></head><body>'
        '<p style="font-size:12pt">Contact-03好，</p>'
        '<p style="font-size:12pt">申请搜索词和联想词搜索优化，辛苦支持，详细见附件。</p>'
        '<table style="border-collapse:collapse;font-family:Microsoft YaHei,Arial,sans-serif;font-size:10pt">'
        f"<thead><tr>{header}</tr></thead><tbody>{''.join(table_rows)}</tbody></table>"
        "</body></html>"
    )
    if signature:
        body = append_signature(body, "html", signature)
    return body


def existing_exact_drafts(ns, subject: str) -> list[dict]:
    hits: list[dict] = []
    try:
        for msg in subject_hits(get_folder(ns, "drafts"), subject):
            current = str(prop(msg, "Subject", ""))
            if current.strip() != subject.strip() or REPLY_PREFIX_RE.match(current):
                continue
            hits.append({
                "subject": current,
                "when": str(prop(msg, "LastModificationTime", "") or prop(msg, "CreationTime", ""))[:19],
                "to": str(prop(msg, "To", "")),
            })
    except Exception:
        pass
    return hits


def resolve_recipients(new) -> tuple[list[dict], list[str]]:
    resolution: list[dict] = []
    unresolved: list[str] = []
    try:
        new.Recipients.ResolveAll()
        for recipient in new.Recipients:
            smtp = ""
            try:
                smtp = exchange_user_smtp(recipient.AddressEntry)
            except Exception:
                smtp = ""
            if not smtp:
                raw = str(prop(recipient, "Address", "") or "")
                smtp = raw if "@" in raw else ""
            item = {
                "type": int(prop(recipient, "Type", 0) or 0),
                "name": str(prop(recipient, "Name", "") or ""),
                "smtp": smtp,
                "resolved": bool(prop(recipient, "Resolved", False)),
            }
            resolution.append(item)
            if not item["resolved"]:
                unresolved.append(item["name"] or smtp or "（未知收件人）")
    except Exception as exc:
        unresolved.append(f"收件人解析校验失败：{exc}")
    return resolution, unresolved


def create_outlook_item(args, report: dict, rows: list[dict], start: date, end: date,
                        attachment: Path, body: str, warnings: list[str]) -> int:
    app = get_outlook()
    ns = get_ns(app)
    subject = args.subject.strip() or DEFAULT_SUBJECT
    drafts = existing_exact_drafts(ns, subject)
    report["existing_exact_drafts"] = drafts
    if drafts:
        warnings.append(
            f"草稿箱已存在同主题草稿 {len(drafts)} 封；为防止重复，默认不再新建。"
            "确认要新建时加 --allow-duplicate。"
        )
        if args.mode == "draft" and not args.allow_duplicate:
            report["result"] = "检测到同主题草稿，已停止创建"
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 3

    new = app.CreateItem(0)
    cc_list = list(CC) + [x for x in args.cc if x.strip()]
    new.To = "; ".join(TO)
    new.CC = "; ".join(cc_list)
    new.Subject = subject
    new.HTMLBody = body

    resolution, unresolved = resolve_recipients(new)
    report["recipient_resolution"] = resolution
    if unresolved:
        warnings.append("以下收件人未解析成功，发送前请手动确认：" + "；".join(unresolved))

    new.Attachments.Add(str(attachment))
    report["mail"] = {
        "to": TO,
        "cc": cc_list,
        "subject": subject,
        "attachment_name": ATTACHMENT_NAME,
        "body_path": report["body_path"],
        "row_count": len(rows),
        "period": {"start": fmt_date(start), "end": fmt_date(end)},
    }

    if args.mode == "preview":
        new.Close(1)
        report["result"] = "仅预览，未创建任何邮件"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0
    if args.mode == "draft":
        new.Save()
        report["result"] = "已保存到 Outlook 草稿箱（未发送）"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0
    if args.mode == "send":
        if not args.confirm:
            new.Close(1)
            raise SystemExit("发送必须显式追加 --confirm；请先预览并让用户确认。")
        if warnings:
            new.Close(1)
            raise SystemExit("存在告警，禁止发送：\n - " + "\n - ".join(warnings))
        new.Send()
        report["result"] = "已通过 Outlook 发送"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0
    new.Close(1)
    raise SystemExit(f"未知 mode: {args.mode}")


def cmd_generate(args) -> int:
    records, trigger = load_records()
    today = date.today()
    start = parse_date(args.start_date) if args.start_date else (parse_date(trigger["due"]) or today)
    end = parse_date(args.end_date) if args.end_date else (add_months(start, 3) if start else today)
    if start is None or end is None or end < start:
        raise SystemExit("日期无效：--start-date / --end-date 需为 YYYY-MM-DD，且结束日期不能早于开始日期。")

    report: dict = {
        "workflow": "搜索优化季度批量申请",
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "today": fmt_date(today),
        "trigger": trigger,
        "forced": bool(args.force),
        "period": {
            "start": fmt_date(start),
            "end": fmt_date(end),
            "rule": "默认从最后申请日 +3 个自然月开始，结束日 = 开始日 +3 个自然月；所有需求统一使用该区间。",
        },
        "source": {
            "wiki_url": f"{WIKI_URL}?sheet={REQUIREMENTS_SHEET_ID}",
            "spreadsheet_token": SPREADSHEET_TOKEN,
            "requirements_sheet_id": REQUIREMENTS_SHEET_ID,
            "records_sheet_id": RECORDS_SHEET_ID,
            "requirements_range": REQUIREMENTS_RANGE,
            "requirements_start_row": 69,
            "skip_hidden_requirements": True,
        },
    }

    if args.mode == "status":
        report["result"] = "仅检查状态，未读取需求表"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    if not trigger["is_due"] and not args.force:
        report["result"] = "尚未满 3 个月，未生成邮件。若需提前演练，加 --force。"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    requirements_raw = fetch_lark_csv(
        REQUIREMENTS_SHEET_ID, REQUIREMENTS_RANGE, skip_hidden=True
    )
    normalized = normalize_requirements(requirements_raw)
    rows = normalized["rows"]
    if not rows:
        raise SystemExit("清洗后没有可申请的需求行，请检查 {FEISHU_SHEET_ID_A} 表。")

    output_dir = Path(args.output_dir) if args.output_dir else (
        Path(tempfile.gettempdir()) / "outlook_app_mail_quarterly" / datetime.now().strftime("%Y%m%d_%H%M%S")
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    attachment = output_dir / ATTACHMENT_NAME
    write_xls(rows, start, end, attachment)

    signature = ""
    if not args.no_signature:
        signature = load_signature("html", DEFAULT_SIGNATURE_HTML)
    body = build_html_body(rows, start, end, signature)
    body_path = output_dir / "邮件正文预览.html"
    body_path.write_bytes(body.encode("utf-8"))
    rows_path = output_dir / "纳入需求行.json"
    rows_path.write_bytes(json.dumps(rows, ensure_ascii=False, indent=2).encode("utf-8"))

    warnings: list[str] = []
    if not signature:
        warnings.append(f"未找到自己的签名文件（{SIGNATURES_DIR}），草稿不会带签名，请自行补上。")
    if normalized["skipped"]:
        warnings.append(f"有 {len(normalized['skipped'])} 行资料不完整，已跳过；详见 skipped。")
    if normalized["duplicate_rows"]:
        warnings.append(
            f"需求总表里有 {len(normalized['duplicate_rows'])} 条重复需求，已按"
            "「关键词+设备类型+应用类型+包名+应用名+内容顺序」合并为唯一行；详见 duplicate_rows。"
        )
    warnings.append(
        "季度批量固定抄送 Contact-19、Contact-16、user-13、user-15、user-09；如还需抄送其他人，可用 --cc 追加。"
    )

    report.update({
        "requirements": {
            "complete_before_dedupe": normalized["complete_before_dedupe"],
            "included_unique_rows": len(rows),
            "duplicates_removed": len(normalized["duplicate_rows"]),
            "blank_rows": normalized["blank_rows"],
            "skipped": normalized["skipped"],
            "duplicate_rows": normalized["duplicate_rows"],
            "normalizations": normalized["normalizations"],
        },
        "attachment": {
            "path": str(attachment),
            "name": ATTACHMENT_NAME,
            "bytes": attachment.stat().st_size,
            "columns": HEADERS,
            "sheets": ["导入模板", "导入字段类型说明", "Sheet3"],
        },
        "body_path": str(body_path),
        "rows_path": str(rows_path),
        "rows_preview": rows[:10],
        "warnings": warnings,
        "result": "",
    })

    return create_outlook_item(args, report, rows, start, end, attachment, body, warnings)


def cmd_record_applied(args) -> int:
    when = parse_date(args.date) if args.date else date.today()
    if when is None:
        raise SystemExit("--date 需为 YYYY-MM-DD")
    records, _ = load_records()
    if any(item["date"] == when for item in records):
        print(json.dumps({
            "result": "该日期已存在于 {FEISHU_SHEET_ID_B}，未重复写入",
            "date": fmt_date(when),
        }, ensure_ascii=False, indent=2))
        return 0
    values = json.dumps([[fmt_date(when), args.status]], ensure_ascii=False)
    cmd = [
        lark_cli_path(), "sheets", "+append",
        "--spreadsheet-token", SPREADSHEET_TOKEN,
        "--sheet-id", RECORDS_SHEET_ID,
        "--range", "A1:B1",
        "--values", values,
    ]
    if args.dry_run:
        cmd.append("--dry-run")
    cp = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if cp.returncode != 0:
        raise SystemExit(f"写入 {FEISHU_SHEET_ID_B} 失败：{cp.stderr or cp.stdout}")
    print(cp.stdout)
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="搜索优化季度批量申请工作流")
    sub = parser.add_subparsers(dest="cmd", required=True)

    generate = sub.add_parser("generate", help="检查周期、生成附件并预览/落草稿")
    generate.add_argument("--mode", choices=["status", "preview", "draft", "send"], default="preview")
    generate.add_argument("--force", action="store_true", help="未满 3 个月时也强制演练生成")
    generate.add_argument("--start-date", default="", help="覆盖统一开始日期，YYYY-MM-DD")
    generate.add_argument("--end-date", default="", help="覆盖统一结束日期，YYYY-MM-DD")
    generate.add_argument("--subject", default=DEFAULT_SUBJECT)
    generate.add_argument("--cc", action="append", default=[], help="追加抄送人，可重复")
    generate.add_argument("--output-dir", default="")
    generate.add_argument("--no-signature", action="store_true")
    generate.add_argument("--allow-duplicate", action="store_true", help="同主题草稿已存在时仍新建")
    generate.add_argument("--confirm", action="store_true")
    generate.set_defaults(func=cmd_generate)

    record = sub.add_parser("record-applied", help="用户确认已发送后，把日期写入 {FEISHU_SHEET_ID_B}")
    record.add_argument("--date", default="", help="实际发送日期，默认今天")
    record.add_argument("--status", default="已申请")
    record.add_argument("--dry-run", action="store_true")
    record.set_defaults(func=cmd_record_applied)
    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
