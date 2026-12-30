#!/usr/bin/env python3
"""月度退款核减邮件生成器。

只读取用户 Outlook 收件箱中 user-08@example.com 发来的上月退款邮件及其 Excel 附件，
按「26年9月份退款核减金额」模板生成 Outlook 草稿。绝不发送、删除邮件或草稿。
"""
from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path

try:
    import openpyxl
except Exception:  # pragma: no cover
    openpyxl = None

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

CATEGORY_KEY = "monthly-refund"
SOURCE_SENDER = "user-08@example.com"
TEMPLATE_SUBJECT = "26年9月份退款核减金额"
TEMPLATE_ENTRY_ID = (
    "{OUTLOOK_ENTRY_ID_A}"
    "{OUTLOOK_ENTRY_ID_B}"
)
XLSX_SUFFIXES = {".xlsx", ".xlsm"}
EXCLUDE_NAME_PARTS = ("会员", "畅玩卡")
TOTAL_TOLERANCE = 0.011
AI_DATA_TABLE = "{COOP_TABLE_NAME}"
# ai-data 网关现在挂了多个连接，必须显式指定，否则 HTTP 400。
AI_DATA_DATASOURCE = "{AI_DATA_CONNECTION}"
AI_DATA_PARTNER_FIELD = "partner"
AI_DATA_TIMEOUT_SECONDS = 60
EMPTY_COMPANY_VALUES = {"", "NA", "N/A", "NULL", "NONE", "-"}


def json_print(payload: dict) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def clean_subject(subject: str) -> str:
    """去掉空白和回复/转发前缀，用于精确识别退款来源主题。"""
    text = str(subject or "").strip()
    while True:
        new = om.strip_fwd_prefix(text).strip()
        if new == text:
            return re.sub(r"\s+", "", new)
        text = new


def source_subject(year: int, month: int) -> str:
    return f"{year}年{month}月退款"


def target_subject(year: int, month: int) -> str:
    return f"{year % 100}年{month}月份退款核减金额"


def body_period(year: int, month: int) -> str:
    return f"{year % 100}年{month}月份"


def table_month(year: int, month: int) -> str:
    return f"{year}年{month}月"


def fmt_number(value: float | int) -> str:
    number = round(float(value), 2)
    if abs(number - round(number)) < 0.005:
        return str(int(round(number)))
    return f"{number:.2f}".rstrip("0").rstrip(".")


def as_number(value) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if not text or text.upper() in {"#N/A", "N/A", "NONE", "NULL", "-"}:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def workday_number(day: date) -> int:
    if is_workday is None:
        raise RuntimeError("缺少 chinesecalendar，请先安装：python -m pip install chinesecalendar")
    count = 0
    for d in range(1, day.day + 1):
        if is_workday(date(day.year, day.month, d)):
            count += 1
    return count if is_workday(day) else 0


def received_dt(msg) -> datetime | None:
    return om.parse_datetime_value(om.prop(msg, "ReceivedTime", ""))


def attachment_names(msg) -> list[str]:
    return [x.get("name", "") for x in om.attachment_info(msg)]


def has_xlsx_attachment(msg) -> bool:
    return any(Path(name).suffix.lower() in XLSX_SUFFIXES for name in attachment_names(msg))


def find_source_mail(ns, year: int, month: int) -> tuple[object | None, list[dict]]:
    """递归扫描收件箱，返回最新一封指定月份、指定发件人的退款邮件。"""
    expected = source_subject(year, month)
    needle = f"{year}年{month}月退款"
    candidates: list[tuple[datetime, object, dict]] = []
    seen: set[str] = set()

    for label, folder in om.iter_scope_folders(ns, "inbox", True):
        try:
            hits = om.subject_hits(folder, needle, limit=30)
        except Exception:
            continue
        for msg in hits:
            try:
                entry_id = str(om.prop(msg, "EntryID", ""))
                if entry_id and entry_id in seen:
                    continue
                if entry_id:
                    seen.add(entry_id)
                subject = clean_subject(str(om.prop(msg, "Subject", "")))
                if subject != expected:
                    continue
                sender = (om.direct_smtp(msg) or "").lower()
                if sender != SOURCE_SENDER:
                    continue
                if not has_xlsx_attachment(msg):
                    continue
                when = received_dt(msg) or datetime.min
                candidates.append((when, msg, {"folder": label, "sender": sender}))
            except Exception:
                continue

    candidates.sort(key=lambda x: x[0], reverse=True)
    if not candidates:
        return None, []
    latest_dt, latest, meta = candidates[0]
    summary = [{
        "subject": str(om.prop(latest, "Subject", "")),
        "received": latest_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "folder": meta["folder"],
        "sender": meta["sender"],
        "attachments": attachment_names(latest),
        "entry_id": str(om.prop(latest, "EntryID", "")),
    }]
    return latest, summary


def find_template_mail(ns):
    """优先在已发送邮件中找 26年9月模板；找不到再用已验证 EntryID。"""
    wanted = clean_subject(TEMPLATE_SUBJECT)
    for kind in ("sent",):
        for _label, folder in om.iter_scope_folders(ns, kind, True):
            try:
                hits = om.subject_hits(folder, TEMPLATE_SUBJECT, limit=10)
            except Exception:
                continue
            for msg in hits:
                if clean_subject(str(om.prop(msg, "Subject", ""))) == wanted:
                    return msg
    try:
        by_id = om.get_by_id(ns, TEMPLATE_ENTRY_ID)
        if clean_subject(str(om.prop(by_id, "Subject", ""))) == wanted:
            return by_id
    except Exception:
        pass
    for kind in ("drafts", "inbox"):
        for _label, folder in om.iter_scope_folders(ns, kind, True):
            try:
                hits = om.subject_hits(folder, TEMPLATE_SUBJECT, limit=10)
            except Exception:
                continue
            for msg in hits:
                if clean_subject(str(om.prop(msg, "Subject", ""))) == wanted:
                    return msg
    return None


def export_xlsx(msg, temp_dir: Path) -> Path:
    attachments = msg.Attachments
    for index in range(1, int(attachments.Count) + 1):
        att = attachments.Item(index)
        name = str(om.prop(att, "FileName", f"attachment_{index}.xlsx"))
        if Path(name).suffix.lower() not in XLSX_SUFFIXES:
            continue
        safe_name = re.sub(r'[<>:"/\\|?*]', "_", name)
        path = temp_dir / safe_name
        att.SaveAsFile(str(path))
        if path.exists() and path.stat().st_size > 0:
            return path
    raise RuntimeError("退款邮件中没有可读取的 .xlsx/.xlsm 附件")


def find_header_row(ws) -> tuple[int, dict[str, int]] | None:
    game_names = {"退款游戏", "游戏名称", "游戏"}
    refund_names = {"CP退款金额", "CP退款"}
    reduction_names = {"CP核减金额", "CP核减"}
    max_row = min(int(ws.max_row or 0), 80)
    max_col = min(int(ws.max_column or 0), 30)
    for row in range(1, max_row + 1):
        values: dict[int, str] = {}
        for col in range(1, max_col + 1):
            value = re.sub(r"\s+", "", str(ws.cell(row, col).value or "")).upper()
            value = re.sub(r"^(求和项|平均值项|计数项):?", "", value)
            values[col] = value
        found_groups: list[dict[str, int]] = []
        for game_col, game_value in values.items():
            if game_value not in {re.sub(r"\s+", "", n).upper() for n in game_names}:
                continue
            refund_cols = [c for c in range(game_col + 1, min(game_col + 8, max_col) + 1)
                           if values.get(c) in {re.sub(r"\s+", "", n).upper() for n in refund_names}]
            reduction_cols = [c for c in range(game_col + 1, min(game_col + 8, max_col) + 1)
                              if values.get(c) in {re.sub(r"\s+", "", n).upper() for n in reduction_names}]
            if refund_cols and reduction_cols:
                found_groups.append({
                    "game": game_col,
                    "cp_refund": refund_cols[0],
                    "cp_reduction": reduction_cols[0],
                })
        if found_groups:
            # 透视表里有时左右并排两张表，优先取最右侧且列关系完整的标准表。
            return row, max(found_groups, key=lambda x: x["game"])
    return None


def read_refund_workbook(path: Path) -> dict:
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl，请先安装：python -m pip install openpyxl")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        preferred = None
        for name in wb.sheetnames:
            ws = wb[name]
            if find_header_row(ws):
                preferred = ws
                if name == "透视表":
                    break
        if preferred is None:
            raise RuntimeError("Excel 中找不到包含「退款游戏 / CP退款金额 / CP核减金额」的表头")

        header = find_header_row(preferred)
        assert header is not None
        header_row, cols = header
        game_col = cols["game"]
        refund_col = cols["cp_refund"]
        reduction_col = cols["cp_reduction"]

        rows: list[dict] = []
        excluded_names: list[str] = []
        mobile_total = None
        pc_total = None
        # 明细按「总计」标记分块：紧邻「手游总计」之前的那一块就是手游明细，
        # 与 PC 块在前还是在后无关（2026-11 起来的源表把手游块放到了 PC 块之前）。
        # 遇到 PC总计 / 总计 说明换块，丢掉缓存，避免把 PC 行算进手游。
        pending: list[dict] = []
        adopted = False

        def adopt_mobile(items: list[dict]) -> None:
            for item in items:
                if any(part in item["compact"] for part in EXCLUDE_NAME_PARTS):
                    excluded_names.append(item["game"])
                    continue
                rows.append({
                    "game": item["game"],
                    "cp_refund": item["cp_refund"],
                    "cp_reduction": item["cp_reduction"],
                })

        for row in range(header_row + 1, int(preferred.max_row or 0) + 1):
            game = re.sub(r"\s+", " ", str(preferred.cell(row, game_col).value or "")).strip()
            if not game:
                continue
            compact = re.sub(r"\s+", "", game)
            cp_refund = as_number(preferred.cell(row, refund_col).value)
            cp_reduction = as_number(preferred.cell(row, reduction_col).value)
            if "手游总计" in compact:
                mobile_total = (cp_refund, cp_reduction)
                if not adopted:
                    adopt_mobile(pending)
                    adopted = True
                pending = []
                continue
            if "PC总计" in compact or compact.upper() == "PC总计":
                pc_total = (cp_refund, cp_reduction)
                pending = []
                continue
            if "总计" in compact:
                pending = []
                continue
            if cp_refund is None and cp_reduction is None:
                continue
            pending.append({
                "game": game,
                "compact": compact,
                "cp_refund": cp_refund or 0.0,
                "cp_reduction": cp_reduction or 0.0,
            })

        if mobile_total is None or mobile_total[0] is None or mobile_total[1] is None:
            raise RuntimeError("Excel 的「透视表」中找不到可用的「手游总计」金额行")
        if not rows:
            raise RuntimeError("手游退款明细过滤后为空")

        refund_sum = sum(r["cp_refund"] for r in rows)
        reduction_sum = sum(r["cp_reduction"] for r in rows)
        if (abs(refund_sum - float(mobile_total[0])) > TOTAL_TOLERANCE or
                abs(reduction_sum - float(mobile_total[1])) > TOTAL_TOLERANCE):
            raise RuntimeError(
                "过滤后的手游金额与「手游总计」不一致："
                f"明细 CP退款={fmt_number(refund_sum)} / 表内={fmt_number(float(mobile_total[0]))}；"
                f"明细 CP核减={fmt_number(reduction_sum)} / 表内={fmt_number(float(mobile_total[1]))}"
            )

        return {
            "sheet": preferred.title,
            "rows": rows,
            "cp_refund_total": refund_sum,
            "cp_reduction_total": reduction_sum,
            "mobile_total": {"cp_refund": float(mobile_total[0]),
                             "cp_reduction": float(mobile_total[1])},
            "excluded_names": excluded_names,
            "header_row": header_row,
        }
    finally:
        wb.close()


class NeedsAttention(RuntimeError):
    """业务数据不完整，需要用户确认，而不是自动猜测。"""


def normalize_game_name(value: str) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def ai_data_executable() -> str:
    candidates = [
        shutil.which("ai-data"),
        str(Path(sys.executable).resolve().parent / "Scripts" / "ai-data.exe"),
        str(Path(sys.executable).resolve().parent / "Scripts" / "ai-data"),
    ]
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return candidate
    raise NeedsAttention(
        "缺少 ai-data CLI，无法从经营表补查新游戏的公司主体。请先安装/修复 ai-data 后重试。"
    )


def ai_data_error_text(stdout: str, stderr: str) -> str:
    raw = (stderr or "").strip() or (stdout or "").strip()
    try:
        payload = json.loads(raw)
    except Exception:
        payload = None
    if isinstance(payload, dict):
        for key in ("message", "error", "detail"):
            value = payload.get(key)
            if value:
                return str(value)[:1200]
    return raw[:1200] or "ai-data 未返回错误详情"


def query_company_map_from_ai_data(games: list[str]) -> tuple[dict[str, str], list[dict]]:
    """按游戏名精确查询经营表最新快照中的合作方/公司主体。

    只接受唯一主体；无记录、主体为空或同一天存在多个主体时返回 needs_attention。
    """
    requested: dict[str, str] = {}
    for game in games:
        key = normalize_game_name(game)
        if key and key not in requested:
            requested[key] = str(game).strip()
    if not requested:
        return {}, []

    executable = ai_data_executable()
    placeholders = ", ".join(["%s"] * len(requested))
    sql = (
        f"SELECT mane, {AI_DATA_PARTNER_FIELD}, eventdate "
        f"FROM {AI_DATA_TABLE} "
        f"WHERE mane IN ({placeholders}) "
        "ORDER BY mane, eventdate DESC"
    )
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    try:
        completed = subprocess.run(
            [executable, "query", sql, "-d", AI_DATA_DATASOURCE, "--params",
             json.dumps(list(requested.values()), ensure_ascii=False), "--format", "json"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=AI_DATA_TIMEOUT_SECONDS,
            env=env,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise NeedsAttention(f"查询经营表公司主体超时（{AI_DATA_TIMEOUT_SECONDS} 秒），请稍后重试。") from exc
    except Exception as exc:
        raise NeedsAttention(f"无法启动 ai-data 查询经营表公司主体：{exc}") from exc

    if completed.returncode != 0:
        raise NeedsAttention(
            "ai-data 查询经营表公司主体失败："
            + ai_data_error_text(completed.stdout, completed.stderr)
        )
    try:
        envelope = json.loads(completed.stdout)
    except Exception as exc:
        raise NeedsAttention("ai-data 查询经营表返回了无法解析的 JSON，请检查 CLI 输出。") from exc
    if not isinstance(envelope, dict) or envelope.get("resultMode") != "inline":
        raise NeedsAttention("ai-data 经营表查询未返回内联结果，无法自动确认游戏公司主体。")

    rows_by_game: dict[str, list[dict]] = {}
    for row in envelope.get("rows") or []:
        game_key = normalize_game_name(row.get("mane", ""))
        if game_key not in requested:
            continue
        company = re.sub(r"\s+", " ", str(row.get(AI_DATA_PARTNER_FIELD) or "")).strip()
        if company.upper() in EMPTY_COMPANY_VALUES:
            company = ""
        rows_by_game.setdefault(game_key, []).append({
            "company": company,
            "eventdate": str(row.get("eventdate") or "").strip(),
        })

    resolved: dict[str, str] = {}
    details: list[dict] = []
    missing: list[str] = []
    missing_dates: list[str] = []
    conflicts: list[str] = []
    for game_key, original_game in requested.items():
        candidates = rows_by_game.get(game_key, [])
        if not candidates:
            missing.append(original_game)
            continue
        dates = [item["eventdate"] for item in candidates if item["eventdate"]]
        if not dates:
            missing_dates.append(original_game)
            continue
        latest_date = max(dates)
        latest_rows = [item for item in candidates if item["eventdate"] == latest_date]
        companies: list[str] = []
        for item in latest_rows:
            if item["company"] and item["company"] not in companies:
                companies.append(item["company"])
        if len(companies) != 1:
            conflicts.append(f"{original_game}（{' / '.join(companies) or '空主体'}）")
            continue
        resolved[game_key] = companies[0]
        details.append({
            "game": original_game,
            "company": companies[0],
            "latest_eventdate": latest_date,
            "source_table": AI_DATA_TABLE,
            "source_field": AI_DATA_PARTNER_FIELD,
        })

    problems = []
    if missing:
        problems.append("经营表未找到：" + "、".join(missing))
    if missing_dates:
        problems.append("经营表缺少最新快照日期：" + "、".join(missing_dates))
    if conflicts:
        problems.append("经营表最新主体不唯一：" + "、".join(conflicts))
    if problems:
        raise NeedsAttention("无法唯一确认游戏公司主体；" + "；".join(problems) + "。请人工确认后再生成草稿。")
    return resolved, details


def resolve_company_map(template_map: dict[str, str], games: list[str]) -> tuple[dict[str, str], dict]:
    """模板映射优先；模板没有的新游戏通过 ai-data 经营表补查。"""
    company_by_game = {
        normalize_game_name(game): str(company).strip()
        for game, company in template_map.items()
        if normalize_game_name(game) and str(company).strip()
    }
    pending: dict[str, str] = {}
    for game in games:
        key = normalize_game_name(game)
        if key and key not in company_by_game and key not in pending:
            pending[key] = str(game).strip()

    resolved, details = query_company_map_from_ai_data(list(pending.values())) if pending else ({}, [])
    company_by_game.update(resolved)
    return company_by_game, {
        "template_mapping_count": len(template_map),
        "queried_table": AI_DATA_TABLE if pending else "",
        "queried_games": list(pending.values()),
        "ai_data_resolved": details,
        "all_resolved": all(normalize_game_name(game) in company_by_game for game in games),
    }


CELL_RE = re.compile(r"<td\b([^>]*)>(.*?)</td>", re.I | re.S)
ROW_RE = re.compile(r"<tr\b[^>]*>.*?</tr>", re.I | re.S)


def cell_text(inner: str) -> str:
    text = re.sub(r"<br\s*/?>", " ", inner, flags=re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text).replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def row_cells(row_html: str) -> list[tuple[str, str]]:
    return [(m.group(1), m.group(2)) for m in CELL_RE.finditer(row_html)]


def set_cell_text(row_html: str, index: int, value: str) -> str:
    """只替换指定 td 内最后一个可见文本节点，保留模板字号、边框和底色。"""
    matches = list(CELL_RE.finditer(row_html))
    if index < 0 or index >= len(matches):
        raise RuntimeError(f"模板表格缺少第 {index + 1} 个单元格")
    match = matches[index]
    inner = match.group(2)
    text_nodes = list(re.finditer(r">([^<>]*)<", inner))
    target = None
    for node in reversed(text_nodes):
        if html.unescape(node.group(1)).replace("\xa0", " ").strip():
            target = node
            break
    if target is None:
        return row_html
    escaped = html.escape(str(value), quote=False)
    new_inner = inner[:target.start(1)] + escaped + inner[target.end(1):]
    return row_html[:match.start(2)] + new_inner + row_html[match.end(2):]


def set_rowspan(row_html: str, value: int) -> str:
    return re.sub(r'rowspan\s*=\s*["\']?\d+', f'rowspan="{value}"', row_html, count=1, flags=re.I)


def extract_template_data(msg) -> dict:
    body = str(om.prop(msg, "HTMLBody", "") or "")
    table_match = re.search(r'<table\b[^>]*id="table_0_0"[^>]*>.*?</table>', body, re.I | re.S)
    if not table_match:
        table_match = re.search(r"<table\b[^>]*>.*?</table>", body, re.I | re.S)
    if not table_match:
        raise NeedsAttention("9月模板中找不到主退款表格")
    table_html = table_match.group(0)
    rows = ROW_RE.findall(table_html)
    if len(rows) < 4:
        raise NeedsAttention("9月模板主表行数不足，无法识别表头、游戏行和汇总行")
    header_cells = [cell_text(inner) for _attrs, inner in row_cells(rows[0])]
    expected_header = ["月份", "用户退款金额", "CP退款金额", "CP核减金额", "公司主体"]
    if header_cells[:5] != expected_header:
        raise NeedsAttention(f"9月模板表头已变化：{header_cells[:5]}")

    company_by_game: dict[str, str] = {}
    for row in rows[1:-1]:
        cells = [cell_text(inner) for _attrs, inner in row_cells(row)]
        if len(cells) == 5:
            game, company = cells[1], cells[4]
        elif len(cells) == 4:
            game, company = cells[0], cells[3]
        else:
            continue
        if game and company:
            company_by_game[re.sub(r"\s+", "", game)] = company

    greeting = "Contact-10，"
    plain_body = str(om.prop(msg, "Body", "") or "")
    for line in plain_body.splitlines():
        line = line.strip()
        if line:
            if len(line) <= 20 and line.endswith(("，", "：", ":", ",")):
                greeting = line
            break

    return {
        "body": body,
        "table_html": table_html,
        "header_row": rows[0],
        "first_game_row": rows[1],
        "plain_game_row": rows[2] if len(rows) >= 5 else rows[1],
        "summary_row": rows[-1],
        "company_by_game": company_by_game,
        "greeting": greeting,
    }


def template_participants(msg) -> dict:
    to_list: list[dict] = []
    cc_list: list[dict] = []
    unresolved: list[str] = []
    try:
        recipients = msg.Recipients
        count = int(recipients.Count)
    except Exception as exc:
        raise NeedsAttention(f"无法读取9月模板收件人：{exc}") from exc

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
            unresolved.append(name or f"recipient_{index}")
            continue
        item = {"name": name, "email": email, "formatted": f"{name} <{email}>" if name else email}
        if kind == 2:
            cc_list.append(item)
        else:
            to_list.append(item)

    if unresolved:
        raise NeedsAttention(f"9月模板有收件人地址未解析：{', '.join(unresolved)}")
    if not to_list:
        raise NeedsAttention("9月模板没有解析出收件人")

    def dedupe(items: list[dict]) -> list[dict]:
        seen: set[str] = set()
        result: list[dict] = []
        for item in items:
            key = item["email"].lower()
            if key not in seen:
                seen.add(key)
                result.append(item)
        return result

    return {"to": dedupe(to_list), "cc": dedupe(cc_list), "unresolved": []}


def build_table(template: dict, year: int, month: int, rows: list[dict],
                company_by_game: dict[str, str]) -> str:
    count = len(rows)
    built_rows = [template["header_row"]]
    for index, item in enumerate(rows):
        row = template["first_game_row"] if index == 0 else template["plain_game_row"]
        if index == 0:
            row = set_rowspan(row, count + 1)
            row = set_cell_text(row, 0, table_month(year, month))
            row = set_cell_text(row, 1, item["game"])
            row = set_cell_text(row, 2, fmt_number(item["cp_refund"]))
            row = set_cell_text(row, 3, fmt_number(item["cp_reduction"]))
            row = set_cell_text(row, 4, company_by_game[re.sub(r"\s+", "", item["game"])])
        else:
            row = set_cell_text(row, 0, item["game"])
            row = set_cell_text(row, 1, fmt_number(item["cp_refund"]))
            row = set_cell_text(row, 2, fmt_number(item["cp_reduction"]))
            row = set_cell_text(row, 3, company_by_game[re.sub(r"\s+", "", item["game"])])
        built_rows.append(row)

    refund_total = sum(item["cp_refund"] for item in rows)
    reduction_total = sum(item["cp_reduction"] for item in rows)
    summary = set_cell_text(template["summary_row"], 1, fmt_number(refund_total))
    summary = set_cell_text(summary, 2, fmt_number(reduction_total))
    built_rows.append(summary)

    table = template["table_html"]
    first_row_at = table.lower().find("<tr")
    last_row_at = table.lower().rfind("</tr>")
    if first_row_at < 0 or last_row_at < 0:
        raise NeedsAttention("9月模板主表结构异常")
    return table[:first_row_at] + "\n".join(built_rows) + table[last_row_at + len("</tr>"):]


def build_body(template: dict, year: int, month: int, rows: list[dict],
               company_by_game: dict[str, str] | None = None,
               company_resolution: dict | None = None) -> tuple[str, dict]:
    company_by_game = company_by_game or template["company_by_game"]
    missing = [item["game"] for item in rows if normalize_game_name(item["game"]) not in company_by_game]
    if missing:
        raise NeedsAttention(
            "以下游戏仍无法确认公司主体，不能猜测，请先补公司主体："
            + "、".join(missing)
        )

    table = build_table(template, year, month, rows, company_by_game)
    full_body = template["body"]
    table_start = full_body.find(template["table_html"])
    if table_start < 0:
        raise NeedsAttention("无法在9月模板正文中定位主表")
    prefix = full_body[:table_start]
    period = body_period(year, month)
    refund_total = sum(item["cp_refund"] for item in rows)
    reduction_total = sum(item["cp_reduction"] for item in rows)
    intro = (
        f"以下为移动端{period}退款情况，CP退款金额累计{fmt_number(refund_total)}元，"
        f"CP核减金额{fmt_number(reduction_total)}元，具体如下还请查收。"
    )
    prefix, intro_count = re.subn(
        r"以下为移动端\d{2}年\d{1,2}月份退款情况，CP退款金额累计[\d,.]+元，"
        r"CP核减金额[\d,.]+元，具体如下还请查收。",
        intro,
        prefix,
        count=1,
    )
    if intro_count != 1:
        raise NeedsAttention("9月模板正文的退款汇总段落已变化，无法安全替换")

    greeting = template["greeting"]
    if greeting in prefix:
        prefix = prefix.replace(greeting, "Contact-10，", 1)

    body = prefix + table + "\n</div>\n</body>\n</html>"
    if "divRplyFwdMsg" in body or "发件人:" in body or "发件人：" in body:
        raise NeedsAttention("生成正文仍包含历史转发链，已停止，避免把旧邮件带入草稿")

    signature = om.load_signature("html", om.DEFAULT_SIGNATURE_HTML)
    if not signature.strip():
        raise NeedsAttention(f"找不到 Outlook 签名：{om.DEFAULT_SIGNATURE_HTML}")
    body = om.append_signature(body, "html", signature)
    return body, {
        "greeting": "Contact-10，",
        "introduction": intro,
        "signature": om.DEFAULT_SIGNATURE_HTML,
        "has_history_chain": False,
        "company_resolution": company_resolution or {},
    }


def find_existing_output(ns, wanted_subject: str, source, include_sent: bool = True) -> dict | None:
    """按来源标识优先、同主题且晚于来源邮件兜底，判断是否已生成/已发送。"""
    source_key = om.source_key_of(source)
    source_at = received_dt(source)
    checks = [("sent", "already_sent"), ("drafts", "draft_pending")] if include_sent else [("drafts", "draft_pending")]
    for kind, status in checks:
        for label, folder in om.iter_scope_folders(ns, kind, True):
            try:
                hits = om.subject_hits(folder, wanted_subject, limit=30)
            except Exception:
                continue
            for msg in hits:
                if clean_subject(str(om.prop(msg, "Subject", ""))) != clean_subject(wanted_subject):
                    continue
                category = om.user_property(msg, om.SOURCE_CATEGORY_PROP)
                msg_source = om.user_property(msg, om.SOURCE_KEY_PROP)
                exact = category == CATEGORY_KEY and msg_source == source_key
                when = om.mail_activity_time(msg, kind)
                newer = bool(source_at and when and when >= source_at)
                if exact or newer:
                    return {
                        "status": status,
                        "folder": label,
                        "subject": str(om.prop(msg, "Subject", "")),
                        "when": when.strftime("%Y-%m-%d %H:%M:%S") if when else "",
                        "exact_source_key": exact,
                    }
    return None


def resolve_recipients(ns, participants: dict) -> dict:
    resolved_to: list[dict] = []
    resolved_cc: list[dict] = []
    unresolved: list[dict] = []
    for target, source_list in (("to", participants["to"]), ("cc", participants["cc"])):
        for item in source_list:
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


def save_draft(ns, subject: str, body: str, participants: dict, source) -> dict:
    drafts = om.get_folder(ns, "drafts")
    draft = drafts.Items.Add(0)  # olMailItem
    try:
        draft.Subject = subject
        draft.HTMLBody = body
        for target_type, items in ((1, participants["to"]), (2, participants["cc"])):
            for item in items:
                recipient = draft.Recipients.Add(item["email"])
                recipient.Type = target_type
                if not recipient.Resolve():
                    raise NeedsAttention(f"草稿收件人无法解析：{item['formatted']}")
        if not draft.Recipients.ResolveAll():
            raise NeedsAttention("草稿存在未解析的收件人，未保存")
        draft.Save()
        om.set_source_properties(draft, source, CATEGORY_KEY)
        draft.Save()
        return {
            "entry_id": str(om.prop(draft, "EntryID", "")),
            "subject": str(om.prop(draft, "Subject", "")),
            "to": "; ".join(item["formatted"] for item in participants["to"]),
            "cc": "; ".join(item["formatted"] for item in participants["cc"]),
            "saved": True,
            "sent": False,
        }
    finally:
        try:
            draft = None
        except Exception:
            pass


def build_payload(year: int, month: int, mode: str, due: dict) -> dict:
    return {
        "category": CATEGORY_KEY,
        "refund_period": f"{year}-{month:02d}",
        "run_mode": mode,
        "due": due,
        "safety": {"draft_only": True, "send_called": False, "delete_called": False},
    }


def generate(mode: str, year: int | None, month: int | None, force: bool, allow_existing: bool = False) -> dict:
    today = date.today()
    if (year is None) != (month is None):
        raise NeedsAttention("--year 和 --month 必须同时提供")
    if year is None or month is None:
        first_of_this_month = date(today.year, today.month, 1)
        previous = first_of_this_month - timedelta(days=1)
        year, month = previous.year, previous.month
    if not (1 <= month <= 12):
        raise NeedsAttention("--month 必须在 1-12 之间")

    ordinal = workday_number(today)
    is_due = ordinal in (1, 2)
    due = {
        "is_due": bool(is_due or force),
        "workday_number": ordinal,
        "today": today.isoformat(),
        "forced": force,
    }
    payload = build_payload(year, month, mode, due)
    if not is_due and not force:
        payload.update(status="not_due",
                       message="今天不是本月第1或第2个中国法定工作日，不巡查退款邮件。")
        return payload

    app = om.get_outlook()
    ns = om.get_ns(app)
    source, source_summary = find_source_mail(ns, year, month)
    if source is None:
        if is_due and ordinal == 2:
            payload.update(status="needs_attention",
                           message=(f"本月第2个工作日仍未在收件箱找到 "
                                    f"user-08@example.com 发来的「{source_subject(year, month)}」"
                                    "及 Excel 附件，请确认对方是否已发送或子文件夹是否同步。"))
        else:
            payload.update(status="waiting",
                           message=f"尚未收到「{source_subject(year, month)}」，保持等待，未生成草稿。")
        return payload

    payload["source"] = source_summary[0]
    if mode != "preview":
        existing = find_existing_output(
            ns, target_subject(year, month), source,
            include_sent=not (mode == "draft" and allow_existing),
        )
        if existing:
            payload.update(status=existing["status"], existing=existing,
                           message="同一来源已处理，保持安静，不重复生成草稿。")
            return payload

    template = find_template_mail(ns)
    if template is None:
        raise NeedsAttention("找不到「26年9月份退款核减金额」模板邮件")
    template_data = extract_template_data(template)
    participants = resolve_recipients(ns, template_participants(template))
    if participants["unresolved"]:
        names = [item["formatted"] for item in participants["unresolved"]]
        raise NeedsAttention("模板收件人未能全部解析：" + "; ".join(names))

    temp_dir = Path(tempfile.mkdtemp(prefix="monthly_refund_"))
    try:
        xlsx_path = export_xlsx(source, temp_dir)
        try:
            workbook = read_refund_workbook(xlsx_path)
        except Exception as exc:
            if isinstance(exc, NeedsAttention):
                raise
            raise NeedsAttention(f"退款 Excel 读取失败：{exc}") from exc
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    company_by_game, company_resolution = resolve_company_map(
        template_data["company_by_game"], [item["game"] for item in workbook["rows"]]
    )
    body, body_meta = build_body(
        template_data, year, month, workbook["rows"], company_by_game, company_resolution
    )
    payload.update({
        "template": {
            "subject": str(om.prop(template, "Subject", "")),
            "entry_id": str(om.prop(template, "EntryID", "")),
        },
        "workbook": {
            "sheet": workbook["sheet"],
            "header_row": workbook["header_row"],
            "rows": workbook["rows"],
            "row_count": len(workbook["rows"]),
            "cp_refund_total": workbook["cp_refund_total"],
            "cp_reduction_total": workbook["cp_reduction_total"],
            "mobile_total": workbook["mobile_total"],
            "excluded_name_parts": list(EXCLUDE_NAME_PARTS),
            "amount_columns": ["CP退款金额", "CP核减金额"],
        },
        "recipients": {
            "to": participants["to"],
            "cc": participants["cc"],
            "all_resolved": True,
        },
        "draft_preview": {
            "subject": target_subject(year, month),
            **body_meta,
            "html_length": len(body),
        },
    })
    if mode == "status":
        payload.update(status="ready", message="来源邮件、Excel、模板、金额和收件人均已校验，可生成草稿。")
        return payload
    if mode == "preview":
        preview_path = Path(tempfile.gettempdir()) / f"monthly_refund_{year}_{month:02d}_preview.html"
        preview_path.write_text(body, encoding="utf-8")
        payload.update(status="preview_ready", html_preview_path=str(preview_path),
                       message="预览已生成，未创建或修改任何 Outlook 草稿。")
        return payload

    draft = save_draft(ns, target_subject(year, month), body, participants, source)
    payload.update(status="draft_created", draft=draft,
                   message="已保存到 Outlook 草稿箱，未发送；请人工检查后自行发送。")
    return payload


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="月度退款核减邮件生成器（只落草稿）")
    sub = parser.add_subparsers(dest="command", required=True)
    gen = sub.add_parser("generate", help="检查或生成退款核减草稿")
    gen.add_argument("--mode", choices=["status", "preview", "draft"], default="status")
    gen.add_argument("--year", type=int)
    gen.add_argument("--month", type=int)
    gen.add_argument("--force", action="store_true",
                     help="忽略第1/第2工作日限制；draft 模式仍会去重")
    gen.add_argument("--allow-existing", action="store_true",
                     help="仅供人工复核：已发送后仍生成草稿；仍会阻止重复草稿")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        payload = generate(args.mode, args.year, args.month, args.force, args.allow_existing)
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
