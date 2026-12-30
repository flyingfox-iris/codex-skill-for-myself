#!/usr/bin/env python3
"""月度代金券预算统计邮件生成器。

读取飞书《{FEISHU_SHEET_NAME_A}》只读数据，以用户 Outlook 已发送中的上一封
“N月代金券预算统计”为模板，生成 Outlook 草稿。绝不发送、删除邮件或写飞书。
"""
from __future__ import annotations

import argparse
import hashlib
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path

try:
    from chinese_calendar import is_workday
except Exception:  # pragma: no cover
    is_workday = None

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

try:
    import outlook_app_mail as om
except Exception as exc:  # pragma: no cover
    print(json.dumps({"status": "error", "message": f"无法导入 Outlook 公共脚本: {exc}"},
                     ensure_ascii=False))
    raise SystemExit(1)

try:
    sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
    sys.stderr.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
except Exception:
    pass

CATEGORY_KEY = "monthly-budget"
SPREADSHEET_TOKEN = "{FEISHU_SPREADSHEET_TOKEN_A}"
SHEET_NAME = "代金券预算"
FEISHU_URL = "https://feishu.example.com/wiki/{FEISHU_WIKI_NODE_TOKEN_A}"
LARK_NODE = Path(shutil.which("node") or "node")
LARK_RUN_JS = Path(r"%USERPROFILE%\AppData\Roaming\npm\node_modules\@larksuite\cli\scripts\run.js")
READ_RANGE = "A1:M100"
TOLERANCE = 0.51

FIELD_SPECS = [
    {"key": "platform_rebate", "col": "B", "label": "平台返利", "required": True},
    {"key": "vip_rebate", "col": "C", "label": "VIP返利", "required": True},
    {"key": "vip_voucher", "col": "D", "label": "VIP代金券", "required": True},
    {"key": "device_marketing", "col": "E", "label": "机型营销", "required": False},
    {"key": "gift_campaign", "col": "F", "label": "赠送类活动", "required": True},
    {"key": "merchant_voucher", "col": "G", "label": "商人代金券-商人消耗", "required": True},
    {"key": "subchannel_gift", "col": "H", "label": "子渠道赠送", "required": True},
    {"key": "data_optimization", "col": "I", "label": "数优", "required": True},
    {"key": "self_campaign", "col": "J", "label": "自营活动", "required": False},
    {"key": "webgame", "col": "K", "label": "页游", "required": True},
    {"key": "total", "col": "L", "label": "合计", "required": True},
    {"key": "self_total", "col": "M", "label": "自营汇总", "required": True},
]
FIELD_BY_COL = {item["col"]: item for item in FIELD_SPECS}
VALUE_KEYS = [item["key"] for item in FIELD_SPECS]
REQUIRED_KEYS = [item["key"] for item in FIELD_SPECS if item["required"]]
LABEL_BY_KEY = {item["key"]: item["label"] for item in FIELD_SPECS}
ROW_RE = re.compile(r"^(\d{4})-(\d{1,2})月(预算|消耗)$")
TEMPLATE_SUBJECT_RE = re.compile(r"^\s*(\d{1,2})月代金券预算统计\s*$")


class NeedsAttention(RuntimeError):
    """数据或模板不满足生成条件，必须由用户处理。"""


def json_print(payload: dict) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def clean_subject(subject: str) -> str:
    text = str(subject or "").strip()
    while True:
        new = om.strip_fwd_prefix(text).strip()
        if new == text:
            return re.sub(r"\s+", "", new)
        text = new


def target_subject(year: int, month: int) -> str:
    return f"{month}月代金券预算统计"


def period_start(year: int, month: int) -> date:
    return date(year, month, 1)


def next_month_start(year: int, month: int) -> date:
    return date(year + (month // 12), (month % 12) + 1, 1)


def period_source_key(year: int, month: int) -> str:
    return hashlib.sha256(f"{CATEGORY_KEY}|{year}-{month:02d}".encode("utf-8")).hexdigest()[:32]


def workday_number(day: date) -> int:
    if is_workday is None:
        raise RuntimeError("缺少 chinesecalendar，请先安装：python -m pip install chinesecalendar")
    return sum(1 for d in range(1, day.day + 1) if is_workday(date(day.year, day.month, d)))


def as_number(value) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("￥", "").replace("¥", "")
    if not text or text.upper() in {"#N/A", "N/A", "NULL", "NONE", "-"}:
        return None
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1]
    try:
        number = float(text)
        return -number if negative else number
    except ValueError:
        return None


def fmt_number(value: float | int | None) -> str:
    if value is None:
        return ""
    number = round(float(value), 2)
    if abs(number - round(number)) < 0.005:
        return f"{int(round(number)):,}"
    return f"{number:,.2f}".rstrip("0").rstrip(".")


def fmt_wan(value: float | int) -> str:
    number = float(value) / 10000.0
    if abs(number - round(number)) < 0.05:
        return f"{int(round(number))}W"
    return f"{number:.1f}".rstrip("0").rstrip(".") + "W"


def delta_text(consumed: float, budget: float) -> str:
    delta = float(consumed) - float(budget)
    if abs(delta) < TOLERANCE:
        return "预算持平"
    if delta > 0:
        return f"超预算约 {fmt_wan(delta)}"
    return f"预算结余约 {fmt_wan(abs(delta))}"


def category_values(record: dict) -> dict:
    def get(key: str) -> float:
        value = record.get(key)
        return float(value) if value is not None else 0.0

    return {
        "overall_budget": get("total"),
        "overall_consumed": get("total"),
        "self_budget": get("self_total"),
        "self_consumed": get("self_total"),
        "merchant_budget": get("merchant_voucher"),
        "merchant_consumed": get("merchant_voucher"),
        "subchannel_budget": sum(get(k) for k in ("subchannel_gift", "data_optimization", "self_campaign", "webgame")),
        "subchannel_consumed": sum(get(k) for k in ("subchannel_gift", "data_optimization", "self_campaign", "webgame")),
    }


def to_float(value) -> float:
    parsed = as_number(value)
    return float(parsed) if parsed is not None else 0.0


def cell_value(cell) -> object:
    if not isinstance(cell, dict):
        return cell
    return cell.get("value")


def validate_record(record: dict, allow_missing: set[str] | None = None) -> list[str]:
    problems: list[str] = []
    label = record.get("label", "")
    allow_missing = allow_missing or set()
    missing = [
        LABEL_BY_KEY[key] for key in REQUIRED_KEYS
        if key not in allow_missing and as_number(record.get(key)) is None
    ]
    if missing:
        problems.append(f"{label} 缺少 {('、'.join(missing))}")
        return problems
    expected_total = sum(to_float(record.get(key)) for key in VALUE_KEYS[:10])
    expected_self = sum(to_float(record.get(key)) for key in VALUE_KEYS[:5])
    if abs(to_float(record.get("total")) - expected_total) > TOLERANCE:
        problems.append(
            f"{label} 合计 L={fmt_number(record.get('total'))}，但 B:K 求和={fmt_number(expected_total)}"
        )
    if abs(to_float(record.get("self_total")) - expected_self) > TOLERANCE:
        problems.append(
            f"{label} 自营汇总 M={fmt_number(record.get('self_total'))}，但 B:F 求和={fmt_number(expected_self)}"
        )
    return problems


def read_feishu_records() -> tuple[list[dict], dict]:
    if not LARK_NODE.exists() or not LARK_RUN_JS.exists():
        raise NeedsAttention("找不到 lark-cli 运行环境；请确认 Node.js 与 @larksuite/cli 已安装")
    cmd = [
        str(LARK_NODE), str(LARK_RUN_JS), "sheets", "+cells-get",
        "--spreadsheet-token", SPREADSHEET_TOKEN,
        "--sheet-name", SHEET_NAME,
        "--range", READ_RANGE,
        "--include", "value,formula",
        "--format", "json",
        "--as", "user",
    ]
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90)
    except Exception as exc:
        raise NeedsAttention(f"读取飞书代金券预算表失败：{exc}") from exc
    if proc.returncode != 0:
        output = (proc.stderr or proc.stdout or "").strip()
        raise NeedsAttention(f"lark-cli 读取失败（exit {proc.returncode}）：{output[-600:]}")
    try:
        payload = json.loads(proc.stdout)
    except Exception as exc:
        raise NeedsAttention(f"lark-cli 返回内容不是合法 JSON：{proc.stdout[:500]}") from exc
    if not payload.get("ok"):
        raise NeedsAttention(f"飞书读取失败：{payload.get('error') or payload}")
    data = payload.get("data") or {}
    if data.get("has_more"):
        raise NeedsAttention("飞书读取结果 has_more=true，数据未完整返回；缩小范围或重试")
    ranges = data.get("ranges") or []
    if len(ranges) != 1:
        raise NeedsAttention(f"飞书读取结果 ranges 数量异常：{len(ranges)}")
    sheet = ranges[0]
    cells = sheet.get("cells") or []
    row_indices = sheet.get("row_indices") or []
    col_indices = sheet.get("col_indices") or []
    expected_cols = ["A"] + [item["col"] for item in FIELD_SPECS]
    if col_indices != expected_cols:
        raise NeedsAttention(f"飞书列顺序异常：期望 {expected_cols}，实际 {col_indices}")
    if len(cells) != len(row_indices):
        raise NeedsAttention("飞书返回的 row_indices 与 cells 行数不一致，拒绝继续")
    if len(cells) < 3:
        raise NeedsAttention("飞书 table returned 少于 3 行，无法读取预算数据")

    records: list[dict] = []
    for row_pos, row in enumerate(cells):
        if len(row) < 13:
            raise NeedsAttention(f"飞书第 {row_indices[row_pos]} 行不足 13 列")
        label = re.sub(r"\s+", "", str(cell_value(row[0]) or ""))
        match = ROW_RE.fullmatch(label)
        if not match:
            continue
        year, month, kind_text = int(match.group(1)), int(match.group(2)), match.group(3)
        record = {
            "label": str(cell_value(row[0]) or "").strip(),
            "year": year,
            "month": month,
            "kind": "budget" if kind_text == "预算" else "consumption",
            "row_index": row_indices[row_pos],
        }
        for col_pos in range(1, 13):
            record[FIELD_BY_COL[expected_cols[col_pos]]["key"]] = as_number(cell_value(row[col_pos]))
        records.append(record)
    if not records:
        raise NeedsAttention("飞书代金券预算表中没有识别到“YYYY-M月预算/消耗”数据行")
    return records, {
        "spreadsheet_token": SPREADSHEET_TOKEN,
        "sheet": SHEET_NAME,
        "range": sheet.get("actual_range") or READ_RANGE,
        "revision": data.get("revision"),
        "row_count": len(records),
    }

def find_target_records(records: list[dict], year: int, month: int) -> tuple[dict, dict]:
    budgets = [r for r in records if (r["year"], r["month"], r["kind"]) == (year, month, "budget")]
    consumptions = [r for r in records if (r["year"], r["month"], r["kind"]) == (year, month, "consumption")]
    if not budgets:
        raise NeedsAttention(f"飞书代金券预算表找不到 {year}-{month}月预算 行")
    if not consumptions:
        raise NeedsAttention(f"飞书代金券预算表找不到 {year}-{month}月消耗 行")
    budget = max(budgets, key=lambda r: r["row_index"])
    consumption = max(consumptions, key=lambda r: r["row_index"])
    problems = validate_record(budget) + validate_record(consumption)
    if problems:
        raise NeedsAttention(
            f"飞书 {year}-{month}月 数据不完整或校验失败：" + "；".join(problems)
            + "。不猜测缺失值为 0，因此未生成草稿。"
        )
    return budget, consumption


def select_display_records(records: list[dict], target_budget: dict,
                           target_consumption: dict) -> list[dict]:
    """固定取“下月预算、本月消耗、本月预算、上月消耗、上月预算”。"""
    year = int(target_budget["year"])
    month = int(target_budget["month"])
    next_start = next_month_start(year, month)
    next_year, next_month = next_start.year, next_start.month
    previous_start = period_start(year, month) - timedelta(days=1)
    previous_year, previous_month = previous_start.year, previous_start.month

    def latest(record_year: int, record_month: int, kind: str) -> dict | None:
        matches = [
            record for record in records
            if (record["year"], record["month"], record["kind"])
            == (record_year, record_month, kind)
        ]
        return max(matches, key=lambda item: item["row_index"]) if matches else None

    next_budget = latest(next_year, next_month, "budget")
    previous_consumption = latest(previous_year, previous_month, "consumption")
    previous_budget = latest(previous_year, previous_month, "budget")

    missing = []
    if next_budget is None:
        missing.append(f"{next_year}-{next_month}月预算")
    if previous_consumption is None:
        missing.append(f"{previous_year}-{previous_month}月消耗")
    if previous_budget is None:
        missing.append(f"{previous_year}-{previous_month}月预算")
    if missing:
        raise NeedsAttention("飞书代金券预算表缺少模板所需行：" + "、".join(missing))

    selected = [next_budget, target_consumption, target_budget,
                previous_consumption, previous_budget]
    problems: list[str] = []
    for record, allow_missing in (
        (next_budget, {"gift_campaign"}),
        (target_consumption, set()),
        (target_budget, set()),
        (previous_consumption, set()),
        (previous_budget, set()),
    ):
        problems.extend(validate_record(record, allow_missing=allow_missing))
    if problems:
        raise NeedsAttention("表格数据校验失败：" + "；".join(problems))
    return selected


def summarize(budget: dict, consumption: dict, next_budget: dict) -> dict:
    def amount(record: dict, key: str) -> float:
        return to_float(record.get(key))

    def subchannel(record: dict) -> float:
        return sum(amount(record, k) for k in
                   ("subchannel_gift", "data_optimization", "self_campaign", "webgame"))

    categories = {
        "整体": {
            "budget": amount(budget, "total"),
            "consumed": amount(consumption, "total"),
        },
        "自有业务": {
            "budget": amount(budget, "self_total"),
            "consumed": amount(consumption, "self_total"),
        },
        "商人业务": {
            "budget": amount(budget, "merchant_voucher"),
            "consumed": amount(consumption, "merchant_voucher"),
        },
        "子渠道": {
            "budget": subchannel(budget),
            "consumed": subchannel(consumption),
        },
    }
    for item in categories.values():
        item["delta"] = item["consumed"] - item["budget"]

    detail_categories = ["自有业务", "商人业务", "子渠道"]
    over = sorted(
        [name for name in detail_categories if categories[name]["delta"] > TOLERANCE],
        key=lambda n: categories[n]["delta"], reverse=True,
    )
    next_items = [
        {"key": item["key"], "label": item["label"],
         "amount": as_number(next_budget.get(item["key"]))}
        for item in FIELD_SPECS[:10]
    ]
    return {
        "categories": categories,
        "overall_delta": categories["整体"]["delta"],
        "overrun_categories": over,
        "next_month_budget": {
            "year": int(next_budget["year"]),
            "month": int(next_budget["month"]),
            "label": next_budget["label"],
            "total": amount(next_budget, "total"),
            "self_total": amount(next_budget, "self_total"),
            "items": next_items,
        },
        "execution_conclusion_generated": False,
    }


def find_template_mail(ns, year: int, month: int):
    candidates: list[tuple[datetime, object, dict]] = []
    seen: set[str] = set()
    for label, folder in om.iter_scope_folders(ns, "sent", True):
        try:
            hits = om.subject_hits(folder, "代金券预算统计", limit=100)
        except Exception:
            continue
        for msg in hits:
            entry_id = str(om.prop(msg, "EntryID", ""))
            if entry_id and entry_id in seen:
                continue
            if entry_id:
                seen.add(entry_id)
            raw_subject = str(om.prop(msg, "Subject", "") or "")
            if om.REPLY_PREFIX_RE.match(raw_subject):
                continue
            subject = om.strip_fwd_prefix(raw_subject).strip()
            match = TEMPLATE_SUBJECT_RE.fullmatch(subject)
            if not match:
                continue
            template_month = int(match.group(1))
            if template_month == month:
                continue
            sent_on = om.parse_datetime_value(om.prop(msg, "SentOn", ""))
            if sent_on is None:
                sent_on = om.parse_datetime_value(om.prop(msg, "LastModificationTime", ""))
            if sent_on is None:
                continue
            item = {
                "subject": raw_subject,
                "clean_subject": subject,
                "sent_on": sent_on.strftime("%Y-%m-%d %H:%M:%S"),
                "entry_id": entry_id,
                "folder": label,
            }
            candidates.append((sent_on, msg, item))
    if not candidates:
        raise NeedsAttention("Outlook 已发送中找不到上一封“N月代金券预算统计”模板邮件")
    candidates.sort(key=lambda x: x[0], reverse=True)
    _when, msg, summary = candidates[0]
    return msg, summary


def template_greeting(msg) -> str:
    plain = str(om.prop(msg, "Body", "") or "")
    for line in plain.splitlines():
        text = line.replace("\xa0", " ").strip()
        if not text:
            continue
        if len(text) <= 30 and text.endswith(("：", ":")):
            return text
        break
    return "Colleague-E好："


def template_participants(msg) -> dict:
    to_list: list[dict] = []
    cc_list: list[dict] = []
    try:
        recipients = msg.Recipients
        count = int(recipients.Count)
    except Exception as exc:
        raise NeedsAttention(f"无法读取模板收件人：{exc}") from exc
    for index in range(1, count + 1):
        recipient = recipients.Item(index)
        name = str(om.prop(recipient, "Name", "") or "").strip()
        kind = int(om.prop(recipient, "Type", 0) or 0)
        email = ""
        try:
            email = om.exchange_user_smtp(recipient.AddressEntry)
        except Exception:
            pass
        if not email:
            raw = str(om.prop(recipient, "Address", "") or "")
            if "@" in raw:
                email = raw
        if not email:
            raise NeedsAttention(f"模板收件人地址未解析：{name or f'recipient_{index}'}")
        item = {
            "name": name,
            "email": email,
            "formatted": f"{name} <{email}>" if name else email,
        }
        if kind == 2:
            cc_list.append(item)
        else:
            to_list.append(item)

    def dedupe(items: list[dict]) -> list[dict]:
        seen: set[str] = set()
        result: list[dict] = []
        for item in items:
            key = item["email"].lower()
            if key not in seen:
                seen.add(key)
                result.append(item)
        return result

    to_list = dedupe(to_list)
    cc_list = dedupe(cc_list)
    if not to_list:
        raise NeedsAttention("模板邮件没有解析出收件人")
    return {"to": to_list, "cc": cc_list, "unresolved": []}


def resolve_recipients(ns, participants: dict) -> dict:
    resolved_to: list[dict] = []
    resolved_cc: list[dict] = []
    unresolved: list[dict] = []
    for target, items in (("to", participants["to"]), ("cc", participants["cc"])):
        for item in items:
            address = item["email"]
            try:
                recipient = ns.CreateRecipient(address)
                recipient.Resolve()
                ok = bool(recipient.Resolved)
            except Exception:
                ok = False
            record = dict(item)
            record["resolved"] = ok
            if ok:
                (resolved_to if target == "to" else resolved_cc).append(record)
            else:
                unresolved.append({"type": target, **record})
    return {"to": resolved_to, "cc": resolved_cc, "unresolved": unresolved}


def build_html(greeting: str, year: int, month: int, summary: dict,
               display_records: list[dict]) -> tuple[str, dict]:
    categories = summary["categories"]
    next_budget = summary["next_month_budget"]
    next_year = int(next_budget["year"])
    next_month = int(next_budget["month"])

    headers1 = [
        ("月份", 1, 2),
        ("自有业务", 5, 1),
        ("商人业务", 1, 1),
        ("子渠道业务", 3, 1),
        ("页游", 1, 1),
        ("合计", 1, 2),
        ("自营汇总", 1, 2),
    ]
    headers2 = [
        "平台返利", "VIP返利", "VIP代金券", "机型营销", "赠送类活动",
        "商人代金券-商人消耗", "子渠道赠送", "数优", "自营活动", "页游",
    ]
    row1 = "".join(
        f'<td rowspan="{rs}" colspan="{cs}" style="{ "background:#d9e2f3;font-weight:bold;text-align:center;" }">'
        f'{html.escape(text)}</td>'
        for text, cs, rs in headers1
    )
    row2 = "".join(
        f'<td style="background:#edf2fa;font-weight:bold;text-align:center;padding:5px 6px;">{html.escape(text)}</td>'
        for text in headers2
    )
    data_rows = []
    for record in display_records:
        values = [fmt_number(record.get(item["key"])) for item in FIELD_SPECS]
        cells = [f'<td style="padding:4px 6px;white-space:nowrap;">{html.escape(record["label"])}</td>']
        cells.extend(
            f'<td style="padding:4px 6px;text-align:right;white-space:nowrap;">{html.escape(value)}</td>'
            for value in values
        )
        data_rows.append("<tr>" + "".join(cells) + "</tr>")

    table_html = (
        '<table cellspacing="0" cellpadding="0" border="1" '
        'style="border-collapse:collapse;border:1px solid #7f7f7f;font-family:Aptos,Calibri,\'Microsoft YaHei\',sans-serif;'
        'font-size:10.5pt;direction:ltr;width:100%;table-layout:auto;">'
        f'<thead><tr>{row1}</tr><tr>{row2}</tr></thead>'
        f'<tbody>{"".join(data_rows)}</tbody></table>'
    )
    link_html = (
        f'<a href="{html.escape(FEISHU_URL, quote=True)}" '
        f'style="color:#0563c1;text-decoration:underline;">{FEISHU_SHEET_NAME_A}</a>'
    )
    overall = categories["整体"]
    own = categories["自有业务"]
    merchant = categories["商人业务"]
    subchannel = categories["子渠道"]
    body = f'''<html><head><meta charset="utf-8"></head><body>
<div style="font-family:Aptos,Calibri,'Microsoft YaHei',sans-serif;font-size:11pt;color:#000000;line-height:1.5;">
<p style="margin:0 0 14px 0;">{html.escape(greeting, quote=False)}</p>
<p style="margin:0 0 8px 0;">本月代金券预算如下：</p>
<p style="margin:0 0 4px 0;">整体预算：月度总预算 {fmt_wan(overall["budget"])}，实际消耗 {fmt_wan(overall["consumed"])}。</p>
<p style="margin:0 0 4px 0;">自有业务：预算 {fmt_wan(own["budget"])}，消耗 {fmt_wan(own["consumed"])}；</p>
<p style="margin:0 0 4px 0;">商人业务：预算 {fmt_wan(merchant["budget"])}，消耗 {fmt_wan(merchant["consumed"])}；</p>
<p style="margin:0 0 8px 0;">子渠道：预算 {fmt_wan(subchannel["budget"])}，消耗 {fmt_wan(subchannel["consumed"])}。</p>
<p style="margin:0 0 12px 0;">完整数据详见飞书文档：{link_html}</p>
{table_html}
<p style="margin:14px 0 0 0;">&nbsp;</p>
</div>
</body></html>'''
    signature = om.load_signature("html", om.DEFAULT_SIGNATURE_HTML)
    if not signature.strip():
        raise NeedsAttention(f"找不到 Outlook 签名：{om.DEFAULT_SIGNATURE_HTML}")
    body = om.append_signature(body, "html", signature)
    return body, {
        "greeting": greeting,
        "signature": om.DEFAULT_SIGNATURE_HTML,
        "execution_month": f"{year}-{month:02d}",
        "budget_month": f"{next_year}-{next_month:02d}",
        "table_rows": [record["label"] for record in display_records],
        "automatic_budget_balance_conclusion": False,
        "has_history_chain": False,
    }


def find_existing_output(ns, year: int, month: int, include_sent: bool = True) -> dict | None:
    wanted = clean_subject(target_subject(year, month))
    source_key = period_source_key(year, month)
    start = datetime.combine(period_start(year, month), datetime.min.time())
    end = start + timedelta(days=90)
    checks = [("sent", "already_sent"), ("drafts", "draft_pending")] if include_sent else [("drafts", "draft_pending")]
    for kind, status in checks:
        for label, folder in om.iter_scope_folders(ns, kind, True):
            try:
                hits = om.subject_hits(folder, target_subject(year, month), limit=50)
            except Exception:
                continue
            for msg in hits:
                if clean_subject(str(om.prop(msg, "Subject", ""))) != wanted:
                    continue
                category = om.user_property(msg, om.SOURCE_CATEGORY_PROP)
                msg_source = om.user_property(msg, om.SOURCE_KEY_PROP)
                exact = category == CATEGORY_KEY and msg_source == source_key
                when = om.mail_activity_time(msg, kind)
                temporal = bool(when and start <= when < end)
                if exact or temporal:
                    return {
                        "status": status,
                        "folder": label,
                        "subject": str(om.prop(msg, "Subject", "")),
                        "when": when.strftime("%Y-%m-%d %H:%M:%S") if when else "",
                        "exact_source_key": exact,
                        "entry_id": str(om.prop(msg, "EntryID", "")),
                        "store_id": str(om.prop(msg.Parent, "StoreID", "")),
                    }
    return None


def set_draft_recipients(draft, participants: dict) -> None:
    while int(draft.Recipients.Count) > 0:
        draft.Recipients.Remove(1)
    for target_type, items in ((1, participants["to"]), (2, participants["cc"])):
        for item in items:
            recipient = draft.Recipients.Add(item["email"])
            recipient.Type = target_type
            if not recipient.Resolve():
                raise NeedsAttention(f"草稿收件人无法解析：{item['formatted']}")
    if not draft.Recipients.ResolveAll():
        raise NeedsAttention("草稿存在未解析的收件人，未保存")


def set_source_properties(draft, year: int, month: int) -> None:
    values = {
        om.SOURCE_KEY_PROP: period_source_key(year, month),
        om.SOURCE_RECEIVED_PROP: f"{year}-{month:02d}",
        om.SOURCE_CATEGORY_PROP: CATEGORY_KEY,
    }
    for name, value in values.items():
        try:
            prop = draft.UserProperties.Find(name)
            if prop is None:
                prop = draft.UserProperties.Add(name, 1, False)  # olText
            prop.Value = value
        except Exception:
            pass


def draft_result(draft, participants: dict, modified_existing: bool = False) -> dict:
    return {
        "entry_id": str(om.prop(draft, "EntryID", "")),
        "subject": str(om.prop(draft, "Subject", "")),
        "to": "; ".join(item["formatted"] for item in participants["to"]),
        "cc": "; ".join(item["formatted"] for item in participants["cc"]),
        "saved": True,
        "sent": False,
        "modified_existing": modified_existing,
    }


def save_draft(ns, subject: str, body: str, participants: dict, year: int, month: int) -> dict:
    drafts = om.get_folder(ns, "drafts")
    draft = drafts.Items.Add(0)  # olMailItem
    try:
        draft.Subject = subject
        set_draft_recipients(draft, participants)
        draft.HTMLBody = body
        draft.Save()
        set_source_properties(draft, year, month)
        draft.Save()
        return draft_result(draft, participants)
    finally:
        try:
            draft = None
        except Exception:
            pass


def update_existing_draft(ns, entry_id: str, store_id: str, subject: str, body: str,
                          participants: dict, year: int, month: int) -> dict:
    if not entry_id:
        raise NeedsAttention("更新现有草稿时必须提供 EntryID")
    try:
        draft = om.get_by_id(ns, entry_id, store_id)
    except Exception as exc:
        raise NeedsAttention(f"找不到要更新的 Outlook 草稿：{exc}") from exc
    if int(om.prop(draft, "Class", 0) or 0) != 43:
        raise NeedsAttention("指定的 EntryID 不是邮件草稿")

    draft_folder_ids = set()
    for _label, folder in om.iter_scope_folders(ns, "drafts", True):
        try:
            draft_folder_ids.add(str(om.prop(folder, "EntryID", "")))
        except Exception:
            pass
    parent_id = str(om.prop(draft.Parent, "EntryID", ""))
    if parent_id not in draft_folder_ids:
        raise NeedsAttention("指定邮件不在 Outlook 草稿箱，拒绝修改已发送邮件")

    if clean_subject(str(om.prop(draft, "Subject", ""))) != clean_subject(subject):
        raise NeedsAttention("指定草稿主题与本期不匹配，拒绝修改")
    category = om.user_property(draft, om.SOURCE_CATEGORY_PROP)
    msg_source = om.user_property(draft, om.SOURCE_KEY_PROP)
    if category != CATEGORY_KEY or msg_source != period_source_key(year, month):
        raise NeedsAttention("指定草稿缺少本期间来源标识，拒绝修改，避免误改其他邮件")

    # 原地改稿只修正数据内容，保留用户在现有草稿里维护的 To/CC/BCC。
    try:
        if not draft.Recipients.ResolveAll():
            raise NeedsAttention("现有草稿存在无法解析的收件人，未修改")
        existing_participants = template_participants(draft)
    except NeedsAttention:
        raise
    except Exception as exc:
        raise NeedsAttention(f"无法读取现有草稿收件人，未修改：{exc}") from exc

    draft.Subject = subject
    draft.HTMLBody = body
    draft.Save()
    set_source_properties(draft, year, month)
    draft.Save()
    result = draft_result(draft, existing_participants, modified_existing=True)
    result["recipient_details"] = existing_participants
    return result


def build_payload(year: int, month: int, mode: str, due: dict) -> dict:
    return {
        "category": CATEGORY_KEY,
        "report_period": f"{year}-{month:02d}",
        "run_mode": mode,
        "due": due,
        "safety": {"draft_only": True, "send_called": False, "delete_called": False},
    }


def generate(mode: str, year: int | None, month: int | None,
             force: bool, allow_existing: bool = False,
             update_existing: bool = False, entry_id: str = "") -> dict:
    if update_existing and mode != "draft":
        raise NeedsAttention("--update-existing 只能与 --mode draft 一起使用")
    if entry_id and not update_existing:
        raise NeedsAttention("--entry-id 必须与 --update-existing 一起使用")
    today = date.today()
    if (year is None) != (month is None):
        raise NeedsAttention("--year 和 --month 必须同时提供")
    if year is None or month is None:
        previous = date(today.year, today.month, 1) - timedelta(days=1)
        year, month = previous.year, previous.month
    if not (1 <= month <= 12):
        raise NeedsAttention("--month 必须在 1-12 之间")

    ordinal = workday_number(today)
    is_due = ordinal == 1
    due = {
        "is_due": bool(is_due or force),
        "workday_number": ordinal,
        "today": today.isoformat(),
        "forced": force,
    }
    payload = build_payload(year, month, mode, due)
    if not is_due and not force:
        payload.update(status="not_due",
                       message="今天不是本月第 1 个中国法定工作日，不检查代金券预算邮件。")
        return payload

    app = om.get_outlook()
    ns = om.get_ns(app)
    existing = find_existing_output(ns, year, month, include_sent=not allow_existing)
    # preview 是只读校验，即使本期已有草稿也必须继续生成预览；
    # draft/status 仍按原逻辑去重，避免误建重复草稿。
    if existing and not update_existing and mode != "preview":
        payload.update(status=existing["status"], existing=existing,
                       message="同期间已有草稿或已发送邮件，保持安静，不重复生成。")
        return payload
    if update_existing and not entry_id:
        if not existing or existing.get("status") != "draft_pending":
            raise NeedsAttention("未找到本期可更新的现有草稿")
        entry_id = str(existing.get("entry_id") or "")

    template, template_summary = find_template_mail(ns, year, month)
    greeting = template_greeting(template)
    participants = template_participants(template)
    resolved = resolve_recipients(ns, participants)
    if resolved["unresolved"]:
        names = [item["formatted"] for item in resolved["unresolved"]]
        raise NeedsAttention("模板收件人未能全部解析：" + "; ".join(names))

    records, data_source = read_feishu_records()
    target_budget, target_consumption = find_target_records(records, year, month)
    display_records = select_display_records(records, target_budget, target_consumption)
    next_budget = display_records[0]
    summary = summarize(target_budget, target_consumption, next_budget)
    body, body_meta = build_html(greeting, year, month, summary, display_records)

    payload.update({
        "template": template_summary,
        "data_source": data_source,
        "recipients": {
            "to": resolved["to"],
            "cc": resolved["cc"],
            "all_resolved": True,
        },
        "summary": summary,
        "draft_preview": {
            "subject": target_subject(year, month),
            **body_meta,
            "html_length": len(body),
        },
    })
    if mode == "status":
        payload.update(status="ready", message="飞书数据、模板、收件人和签名均已校验，可生成草稿。")
        return payload
    if mode == "preview":
        preview_path = Path(tempfile.gettempdir()) / f"monthly_coupon_budget_{year}_{month:02d}_preview.html"
        preview_path.write_text(body, encoding="utf-8")
        payload.update(status="preview_ready", html_preview_path=str(preview_path),
                       message="预览已生成，未创建或修改任何 Outlook 草稿。")
        return payload

    if update_existing:
        store_id = ""
        if existing and existing.get("entry_id") == entry_id:
            store_id = str(existing.get("store_id") or "")
        draft = update_existing_draft(
            ns, entry_id, store_id, target_subject(year, month), body,
            resolved, year, month,
        )
        if draft.get("recipient_details"):
            details = draft["recipient_details"]
            payload["recipients"] = {
                "to": details["to"],
                "cc": details["cc"],
                "all_resolved": True,
            }
        payload.update(status="draft_updated", draft=draft,
                       message="已原地更新现有 Outlook 草稿，未发送；请人工检查后自行发送。")
        return payload

    draft = save_draft(ns, target_subject(year, month), body, resolved, year, month)
    payload.update(status="draft_created", draft=draft,
                   message="已保存到 Outlook 草稿箱，未发送；请人工检查后自行发送。")
    return payload


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="月度代金券预算统计邮件生成器（只落草稿）")
    sub = parser.add_subparsers(dest="command", required=True)
    gen = sub.add_parser("generate", help="检查或生成代金券预算统计草稿")
    gen.add_argument("--mode", choices=["status", "preview", "draft"], default="status")
    gen.add_argument("--year", type=int)
    gen.add_argument("--month", type=int)
    gen.add_argument("--force", action="store_true",
                     help="忽略第 1 个中国法定工作日限制；draft 模式仍会去重")
    gen.add_argument("--allow-existing", action="store_true",
                     help="仅供人工复核：已发送后仍允许生成草稿；仍会阻止重复草稿")
    gen.add_argument("--update-existing", action="store_true",
                     help="仅更新现有本期 Outlook 草稿，不新建；必须配合 --mode draft")
    gen.add_argument("--entry-id", default="",
                     help="现有草稿的 Outlook EntryID；与 --update-existing 一起使用")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        payload = generate(
            args.mode, args.year, args.month, args.force, args.allow_existing,
            args.update_existing, args.entry_id,
        )
        json_print(payload)
        return 0 if payload.get("status") not in {"needs_attention", "error"} else 2
    except NeedsAttention as exc:
        json_print({"status": "needs_attention", "message": str(exc),
                    "safety": {"draft_only": True, "send_called": False, "delete_called": False}})
        return 2
    except Exception as exc:
        json_print({"status": "error", "message": str(exc),
                    "safety": {"draft_only": True, "send_called": False, "delete_called": False}})
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
