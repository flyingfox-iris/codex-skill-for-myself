#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""特殊资源申请（新流程）邮件草稿生成器。

巡查飞书《{FEISHU_SHEET_NAME_B}》表，发现新的申请行后按
“投放产品 + 期望上线日期”聚合成一封申请邮件，只写入 Outlook 草稿箱。

绝不发送、绝不删除任何邮件或草稿，绝不写飞书。
"""
from __future__ import annotations

import argparse
import hashlib
import html
import json
import re
import subprocess
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import outlook_app_mail as om  # noqa: E402

CATEGORY_KEY = "special-resource"
WIKI_TOKEN = "{FEISHU_BASE_TOKEN_A}"
BASE_TOKEN = "{FEISHU_APP_TOKEN_B}"
TABLE_ID = "{FEISHU_TABLE_ID_A}"
VIEW_ID = "{FEISHU_VIEW_ID_A}"
FEISHU_URL = (
    f"https://feishu.example.com/wiki/{WIKI_TOKEN}"
    f"?table={TABLE_ID}&view={VIEW_ID}"
)
LARK_NODE = Path(shutil.which("node") or "node")
LARK_RUN_JS = Path(
    r"%USERPROFILE%\AppData\Roaming\npm\node_modules\@larksuite\cli\scripts\run.js"
)
LARK_PROFILE = "{LARK_CLI_PROFILE_ID}"  # Self profile，不允许回退到其他身份
STATE_DIR = SCRIPT_DIR.parent / "state"
STATE_PATH = STATE_DIR / "special_resource_state.json"
KA_CONFIG_PATH = STATE_DIR / "special_resource_ka_groups.json"

GREETING = "Contact-03，"
SUBJECT_SUFFIX = "特殊资源申请"
BODY_TEMPLATE = "重点手游《{game}》{month}月{day}日首发，为配合首发节点现申请特殊资源推广，辛苦审核"
TABLE_CAPTION = "飞书相关游戏行信息"

TO_FIXED = [{"name": "Contact-03", "email": "user-03@example.com"}]
CC_FIXED = [
    {"name": "Contact-07", "email": "user-07@example.com"},
    {"name": "Contact-19", "email": "user-19@example.com"},
    {"name": "Contact-16", "email": "user-16@example.com"},
]

# 表里没有“KA组”列，只能由申请人CM推导；CM 姓名/邮箱绝不写进邮件。
DEFAULT_KA_MAP = {
    "Contact-05": "一组",
    "Contact-15": "一组",
    "Colleague-B": "一组",
    "Colleague-C": "二组",
    "Contact-18": "二组",
    "Contact-13": "三组",
    "Colleague-A": "三组",
}

# 用户点名的三个字段：无论有没有数据都进正文表格，空值只留空不编造。
ALWAYS_FIELDS = [
    {"key": "special_spec", "label": "特殊要求/超规范点"},
    {"key": "inner_approval", "label": "内部审批"},
    {"key": "line_approval", "label": "产线审批"},
]
# 其余字段“这一组里有数据才写入”。
OPTIONAL_FIELDS = [
    {"key": "lines", "label": "产线"},
    {"key": "resource", "label": "资源位类型"},
    {"key": "start_text", "label": "期望上线时间"},
    {"key": "end_text", "label": "期望下线时间"},
    {"key": "rating", "label": "游戏评级"},
    {"key": "month", "label": "申请月份"},
    {"key": "est_downloads", "label": "预估下载量"},
    {"key": "est_revenue", "label": "预估营收"},
    {"key": "remark", "label": "备注"},
]
LABEL_BY_KEY = {item["key"]: item["label"] for item in (ALWAYS_FIELDS + OPTIONAL_FIELDS)}


class NeedsAttention(RuntimeError):
    """数据不满足生成条件，必须由用户处理，不允许猜测。"""


def json_print(payload: dict) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def clean_subject(subject: str) -> str:
    text = str(subject or "").strip()
    while True:
        new = om.strip_fwd_prefix(text).strip()
        if new == text:
            return re.sub(r"\s+", "", new)
        text = new


def target_subject(game: str) -> str:
    return f"{game}{SUBJECT_SUFFIX}"


def source_key_for(group: dict) -> str:
    raw = "|".join((
        CATEGORY_KEY,
        group["game"],
        group["launch_date"],
        ",".join(sorted(group["records"])),
    ))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]


def content_fingerprint(rows: list[dict]) -> str:
    """行内容指纹：用于发现“同一个申请被改过”，改过要重新核对。"""
    parts = []
    for row in sorted(rows, key=lambda r: r["record_id"]):
        body = "|".join(
            f"{key}={row['values'].get(key, '')}"
            for key in list(LABEL_BY_KEY) + ["product"]
        )
        parts.append(f"{row['record_id']}:{body}")
    return hashlib.sha256("||".join(parts).encode("utf-8")).hexdigest()[:32]


def load_ka_map() -> dict:
    """KA 组映射。配置文件优先，便于以后新增 CM 时不改代码。"""
    mapping = dict(DEFAULT_KA_MAP)
    if KA_CONFIG_PATH.exists():
        try:
            raw = json.loads(KA_CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception as exc:
            raise NeedsAttention(f"KA组配置文件无法解析：{KA_CONFIG_PATH}（{exc}）") from exc
        custom = raw.get("ka_map") if isinstance(raw, dict) else None
        if isinstance(custom, dict):
            for name, group in custom.items():
                if str(name).strip() and str(group).strip():
                    mapping[str(name).strip()] = str(group).strip()
    return mapping


def load_state() -> dict:
    if not STATE_PATH.exists():
        return {"version": 1, "entries": {}, "ignored": {}}
    try:
        state = json.loads(STATE_PATH.read_text(encoding="utf-8"))
    except Exception as exc:
        raise NeedsAttention(f"巡查状态文件无法解析：{STATE_PATH}（{exc}）") from exc
    if not isinstance(state, dict):
        raise NeedsAttention("巡查状态文件格式异常（不是对象）")
    state.setdefault("version", 1)
    if not isinstance(state.get("entries"), dict):
        state["entries"] = {}
    if not isinstance(state.get("ignored"), dict):
        state["ignored"] = {}
    return state


def save_state(state: dict) -> None:
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    tmp = STATE_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(STATE_PATH)


# --------------------------------------------------------------------------- #
# 飞书读取（只读）
# --------------------------------------------------------------------------- #
def _record_dump_path() -> Path:
    """lark-cli 只允许写到 cwd/临时目录，落到临时目录后再归档到 state。"""
    return Path(tempfile.gettempdir()) / "special_resource_last_records.ndjson"


def _archive_records(record_file: Path) -> str:
    try:
        STATE_DIR.mkdir(parents=True, exist_ok=True)
        dst = STATE_DIR / "special_resource_last_records.ndjson"
        shutil.copyfile(record_file, dst)
        return str(dst)
    except Exception:
        return ""


def run_lark(args: list[str], timeout: int = 120) -> subprocess.CompletedProcess:
    if not LARK_NODE.exists() or not LARK_RUN_JS.exists():
        raise NeedsAttention("找不到 lark-cli 运行环境；请确认 Node.js 与 @larksuite/cli 已安装")
    cmd = [str(LARK_NODE), str(LARK_RUN_JS)] + args + ["--profile", LARK_PROFILE, "--as", "user"]
    try:
        return subprocess.run(cmd, capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=timeout)
    except Exception as exc:
        raise NeedsAttention(f"调用 lark-cli 失败：{exc}") from exc


def field_list() -> dict:
    """读取字段清单，用来确认表结构没有漂移到别的列名上。"""
    proc = run_lark([
        "base", "+field-list",
        "--base-token", BASE_TOKEN,
        "--table-id", TABLE_ID,
        "--format", "json",
    ])
    if proc.returncode != 0:
        raise NeedsAttention(
            f"读取特殊资源表字段失败（exit {proc.returncode}）：{(proc.stderr or proc.stdout or '').strip()[-500:]}"
        )
    try:
        payload = json.loads(proc.stdout)
    except Exception as exc:
        raise NeedsAttention(f"字段清单不是合法 JSON：{proc.stdout[:400]}") from exc
    data = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(data, dict):
        raise NeedsAttention(f"字段清单返回结构异常：{str(payload)[:400]}")
    items = data.get("items") or data.get("fields") or []
    cols = {}
    for item in items:
        name = str(item.get("name") or item.get("field_name") or "").strip()
        if name:
            cols[name] = {
                "type": str(item.get("type") or ""),
                "id": str(item.get("id") or item.get("field_id") or ""),
            }
    if not cols:
        raise NeedsAttention("字段清单为空，无法确认表结构")
    wanted = [item["label"] for item in (ALWAYS_FIELDS + OPTIONAL_FIELDS)] + ["投放产品", "申请人CM"]
    missing = [name for name in wanted if name not in cols]
    if missing:
        raise NeedsAttention(f"特殊资源表缺少预期字段：{missing}；表结构可能已调整，停止生成以免写错内容")
    return cols


def read_records() -> tuple[list[dict], dict]:
    proc = run_lark([
        "base", "+record-list",
        "--base-token", BASE_TOKEN,
        "--table-id", TABLE_ID,
        "--view-id", VIEW_ID,
        "--format", "ndjson",
        "--output", str(_record_dump_path()),
        "--overwrite",
    ])
    if proc.returncode != 0:
        raise NeedsAttention(
            f"读取特殊资源申请表失败（exit {proc.returncode}）：{(proc.stderr or proc.stdout or '').strip()[-500:]}"
        )
    try:
        manifest = json.loads(proc.stdout)
    except Exception as exc:
        raise NeedsAttention(f"lark-cli 未返回合法 manifest：{proc.stdout[:400]}") from exc
    record_file = Path(str(manifest.get("record_file") or ""))
    if not record_file.exists():
        raise NeedsAttention(f"lark-cli 声明的记录文件不存在：{record_file}")
    columns = manifest.get("columns") or {}
    if "record_id" not in columns:
        raise NeedsAttention("返回结果缺少 record_id 列，无法做新增行判定")
    if manifest.get("has_more"):
        raise NeedsAttention("飞书返回 has_more=true，记录未完整取回；本轮不落草稿，避免漏判")

    records: list[dict] = []
    for line in record_file.read_text(encoding="utf-8", errors="replace").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            row = json.loads(line)
        except Exception as exc:
            raise NeedsAttention(f"飞书记录行无法解析：{line[:200]}（{exc}）") from exc
        if not str(row.get("record_id") or ""):
            raise NeedsAttention("存在没有 record_id 的记录行，无法建立巡查记录")
        records.append(row)
    if not records:
        raise NeedsAttention("特殊资源申请表当前没有返回任何记录行")
    archived = _archive_records(record_file)
    return records, {
        "rev": manifest.get("rev"),
        "records_count": manifest.get("records_count", len(records)),
        "columns": list(columns),
        "records_archive": archived,
    }

# --------------------------------------------------------------------------- #
# 记录归一化
# --------------------------------------------------------------------------- #
def cell_to_text(value) -> str:
    """把飞书单元格转成展示文本；空值统一成空串，绝不猜成 0 或“无”。"""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "是" if value else "否"
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, list):
        parts = []
        for item in value:
            if isinstance(item, dict):
                name = str(item.get("name") or item.get("text") or item.get("label") or "").strip()
                if name:
                    parts.append(name)
            elif item is None:
                continue
            else:
                text = cell_to_text(item)
                if text:
                    parts.append(text)
        return "、".join(parts)
    if isinstance(value, dict):
        for key in ("text", "name", "value", "link"):
            text = cell_to_text(value.get(key))
            if text:
                return text
        return ""
    return str(value).strip()


def parse_record_datetime(value) -> datetime | None:
    """飞书 datetime 形如 2026-12-14T10:00:00.000+08:00，按本地日历日取值。"""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        seconds = float(value) / 1000.0 if abs(float(value)) > 1e11 else float(value)
        try:
            return datetime.fromtimestamp(seconds)
        except Exception:
            return None
    if isinstance(value, list):
        value = value[0] if value else None
    text = str(value or "").strip()
    if not text:
        return None
    normalized = re.sub(r"\.\d+", "", text).replace("Z", "+00:00")
    try:
        parsed = datetime.fromisoformat(normalized)
    except ValueError:
        return om.parse_datetime_value(text)
    if parsed.tzinfo is not None:
        parsed = parsed.astimezone()
    return parsed.replace(tzinfo=None)


def cm_names(value) -> list[str]:
    """申请人CM -> 姓名列表（仅用于推导 KA 组，不进邮件）。"""
    if not isinstance(value, list):
        return []
    names = []
    for item in value:
        if isinstance(item, dict):
            name = str(item.get("name") or "").strip()
        else:
            name = cell_to_text(item)
        if name:
            names.append(name)
    return names


def ka_group_for(cms: list[str], ka_map: dict) -> tuple[str, list[str]]:
    """CM 推导 KA 组。多个 CM 同组可用；跨组或未知一律报出来，不猜。"""
    if not cms:
        return "", ["缺少申请人CM，无法确定KA组"]
    groups = []
    unknown = []
    for name in cms:
        group = str(ka_map.get(name) or "").strip()
        if not group:
            unknown.append(name)
        elif group not in groups:
            groups.append(group)
    problems = []
    if unknown:
        # 只暴露姓名，不写进邮件；姓名在通知里出现是安全的，便于用户补映射。
        problems.append(f"CM未配置KA组映射：{unknown}")
    if len(groups) > 1:
        problems.append(f"同一行CM跨多个KA组：{groups}")
    group = groups[0] if len(groups) == 1 else ""
    return group, problems


def normalize_record(record: dict, ka_map: dict) -> dict:
    payload = record.get("fields") if isinstance(record.get("fields"), dict) else record
    product = cell_to_text(payload.get("投放产品"))
    cms = cm_names(payload.get("申请人CM"))
    ka_group, ka_problems = ka_group_for(cms, ka_map)
    start_dt = parse_record_datetime(payload.get("期望上线时间"))
    end_dt = parse_record_datetime(payload.get("期望下线时间"))
    values = {
        "special_spec": cell_to_text(payload.get("特殊要求/超规范点")),
        "inner_approval": cell_to_text(payload.get("内部审批")),
        "line_approval": cell_to_text(payload.get("产线审批")),
        "lines": cell_to_text(payload.get("产线")),
        "resource": cell_to_text(payload.get("资源位类型")),
        "start_text": start_dt.strftime("%Y-%m-%d %H:%M") if start_dt else "",
        "end_text": end_dt.strftime("%Y-%m-%d %H:%M") if end_dt else "",
        "rating": cell_to_text(payload.get("游戏评级")),
        "month": cell_to_text(payload.get("申请月份")),
        "est_downloads": cell_to_text(payload.get("预估下载量")),
        "est_revenue": cell_to_text(payload.get("预估营收")),
        "remark": cell_to_text(payload.get("备注")),
    }
    present_keys = [key for key, text in values.items() if text]
    return {
        "record_id": str(record.get("record_id") or "").strip(),
        "product": product,
        "cms": cms,
        "ka_group": ka_group,
        "ka_problems": ka_problems,
        "start_dt": start_dt,
        "end_dt": end_dt,
        "empty": (not product) and (not cms) and (not values["resource"]) and (not start_dt) and not present_keys,
        "values": values,
        "present_keys": present_keys,
    }


def build_groups(rows: list[dict], ka_map: dict) -> tuple[list[dict], list[dict], list[dict]]:
    """按“投放产品 + 上线日期”聚合，同一款游戏多个资源位合成一封申请。"""
    grouped: dict[tuple[str, str], list[dict]] = {}
    placeholder: list[dict] = []
    invalid: list[dict] = []
    for row in rows:
        if row["empty"]:
            placeholder.append({"record_id": row["record_id"], "reason": "整行为空（表内占位行），未纳入"})
            continue
        if not row["product"]:
            invalid.append({"record_id": row["record_id"], "reason": "有内容但“投放产品”为空，无法生成主题"})
            continue
        if row["start_dt"] is None:
            invalid.append({"record_id": row["record_id"], "reason": f"《{row['product']}》缺少期望上线时间，无法写首发日期"})
            continue
        grouped.setdefault((row["product"], row["start_dt"].strftime("%Y-%m-%d")), []).append(row)

    groups: list[dict] = []
    for (game, launch_date), members in grouped.items():
        start = min(row["start_dt"] for row in members)
        end = max((row["end_dt"] for row in members if row["end_dt"]), default=None)
        groups_by_cms = sorted({row["ka_group"] for row in members if row["ka_group"]})
        unknown_cms = sorted({name for row in members for name in row["cms"] if name not in ka_map})
        warnings: list[str] = []
        for row in members:
            warnings.extend(row["ka_problems"])
        if len(groups_by_cms) > 1:
            warnings.append(f"同一申请内的KA组不一致：{groups_by_cms}，请确认拆分为多封邮件")
        if start < datetime.now():
            days = (datetime.now() - start).days
            warnings.append(
                f"期望上线时间({start.strftime('%Y-%m-%d')})已过约{days}天，"
                "疑似历史行，请确认是否仍需申请"
            )
        if end is not None and start is not None and end < start:
            warnings.append(f"期望下线时间({end.strftime('%Y-%m-%d %H:%M')})早于上线时间({start.strftime('%Y-%m-%d %H:%M')})，请核对")
        group = {
            "game": game,
            "launch_date": launch_date,
            "month": start.month,
            "day": start.day,
            "start_dt": start,
            "end_dt": end,
            "rows": members,
            "records": [row["record_id"] for row in members],
            "cms": sorted({name for row in members for name in row["cms"]}),
            "unknown_cms": unknown_cms,
            "ka_groups": groups_by_cms,
            "row_count": len(members),
            "fingerprint": content_fingerprint(members),
        }
        group["source_key"] = source_key_for(group)
        group["subject"] = target_subject(game)
        group["body_text"] = BODY_TEMPLATE.format(game=game, month=group["month"], day=group["day"])
        if len(groups_by_cms) == 1:
            group["ka_group"] = groups_by_cms[0]
        else:
            group["ka_group"] = ""
            if not unknown_cms:
                warnings.append("无法唯一确定KA组，未生成草稿")
        group["warnings"] = sorted(set(warnings))
        group["blocking"] = bool(group["unknown_cms"]) or (not group["ka_group"])
        groups.append(group)

    groups.sort(key=lambda g: (g["start_dt"] or datetime.min, g["game"]))
    return groups, placeholder, invalid

# --------------------------------------------------------------------------- #
# 邮件正文
# --------------------------------------------------------------------------- #
def present_optional_keys(rows: list[dict]) -> list[str]:
    """可选字段按固定列序，只保留整组里至少有一行有值的。"""
    used = {key for row in rows for key in row["present_keys"]}
    return [item["key"] for item in OPTIONAL_FIELDS if item["key"] in used]


def build_info_table(rows: list[dict], optional_keys: list[str]) -> tuple[str, list[str]]:
    headers = ["投放产品"] + [LABEL_BY_KEY[key] for key in optional_keys] + [
        LABEL_BY_KEY[item["key"]] for item in ALWAYS_FIELDS
    ]
    head_html = "".join(
        f'<th style="background:#d9e2f3;font-weight:bold;text-align:center;'
        f'padding:5px 8px;white-space:nowrap;">{html.escape(name)}</th>'
        for name in headers
    )
    body_rows = []
    for row in sorted(rows, key=lambda r: r["record_id"]):
        values = dict(row["values"])
        values["product"] = row["product"]
        cells = []
        for key in ["product"] + optional_keys + [item["key"] for item in ALWAYS_FIELDS]:
            text = values.get(key, "")
            align = "text-align:right;" if key in ("est_downloads", "est_revenue") else ""
            cells.append(
                f'<td style="padding:4px 8px;{align}white-space:nowrap;">{html.escape(text)}</td>'
            )
        body_rows.append("<tr>" + "".join(cells) + "</tr>")
    table_html = (
        '<table cellspacing="0" cellpadding="0" border="1" '
        'style="border-collapse:collapse;border:1px solid #7f7f7f;'
        "font-family:Aptos,Calibri,'Microsoft YaHei',sans-serif;font-size:10.5pt;\">"
        f'<thead><tr>{head_html}</tr></thead><tbody>{"".join(body_rows)}</tbody></table>'
    )
    return table_html, headers


def build_body(group: dict) -> tuple[str, dict]:
    optional_keys = present_optional_keys(group["rows"])
    table_html, headers = build_info_table(group["rows"], optional_keys)
    link = (
        f'<a href="{html.escape(FEISHU_URL, quote=True)}" '
        'style="color:#0563c1;text-decoration:underline;">{FEISHU_SHEET_NAME_B}</a>'
    )
    body = f'''<html><head><meta charset="utf-8"></head><body>
<div style="font-family:Aptos,Calibri,'Microsoft YaHei',sans-serif;font-size:11pt;color:#000000;line-height:1.5;">
<p style="margin:0 0 14px 0;">{html.escape(GREETING, quote=False)}</p>
<p style="margin:0 0 10px 0;">{html.escape(group["body_text"], quote=False)}</p>
<p style="margin:0 0 12px 0;">申请人KA组：{html.escape(group["ka_group"])}</p>
<p style="margin:0 0 6px 0;">{html.escape(TABLE_CAPTION)}（{link}）：</p>
{table_html}
<p style="margin:14px 0 0 0;">&nbsp;</p>
</div>
</body></html>'''
    signature = om.load_signature("html", om.DEFAULT_SIGNATURE_HTML)
    if not signature.strip():
        raise NeedsAttention(f"找不到 Outlook 签名：{om.DEFAULT_SIGNATURE_HTML}；模板要求带签名，未生成草稿")
    body = om.append_signature(body, "html", signature)
    return body, {
        "columns": headers,
        "optional_columns": [LABEL_BY_KEY[key] for key in optional_keys],
        "always_columns": [LABEL_BY_KEY[item["key"]] for item in ALWAYS_FIELDS],
        "ka_group": group["ka_group"],
        "signature": om.DEFAULT_SIGNATURE_HTML,
        "cm_in_body": False,
    }


# --------------------------------------------------------------------------- #
# Outlook 去重 / 落草稿
# --------------------------------------------------------------------------- #
def participants() -> dict:
    return {"to": [dict(item) for item in TO_FIXED], "cc": [dict(item) for item in CC_FIXED]}


def resolve_participants(ns) -> dict:
    resolved = {"to": [], "cc": [], "unresolved": []}
    for target, items in (("to", TO_FIXED), ("cc", CC_FIXED)):
        for item in items:
            record = dict(item)
            record["formatted"] = f"{item['name']} <{item['email']}>"
            try:
                recipient = ns.CreateRecipient(item["email"])
                recipient.Resolve()
                record["resolved"] = bool(recipient.Resolved)
            except Exception:
                record["resolved"] = False
            bucket = resolved["to"] if target == "to" else resolved["cc"]
            (bucket if record["resolved"] else resolved["unresolved"]).append(record)
    if resolved["unresolved"]:
        raise NeedsAttention(f"收件人/抄送地址无法解析：{resolved['unresolved']}；未生成草稿")
    return resolved


def scan_existing_mail(ns) -> dict:
    """按主题扫草稿箱和已发送，返回主题 -> 状态。"""
    found: dict[str, dict] = {}
    for kind, status in (("sent", "already_sent"), ("drafts", "draft_pending")):
        for _label, folder in om.iter_scope_folders(ns, kind, True):
            for msg in om.subject_hits(folder, SUBJECT_SUFFIX, limit=200):
                subject = str(om.prop(msg, "Subject", ""))
                if SUBJECT_SUFFIX not in subject:
                    continue
                key = clean_subject(subject)
                entry = found.setdefault(key, {})
                entry.setdefault(status, []).append({
                    "subject": subject,
                    "folder": _label,
                    "when": str(om.prop(msg, "SentOn" if kind == "sent" else "LastModificationTime", ""))[:19],
                    "source_key": om.user_property(msg, om.SOURCE_KEY_PROP),
                    "entry_id": str(om.prop(msg, "EntryID", "")),
                })
    return found


def match_existing(group: dict, state: dict, existing: dict) -> str:
    """三重去重：状态来源键、草稿箱、已发送。命中即静默跳过。"""
    key = group["source_key"]
    for record in state["entries"].values():
        if record.get("source_key") == key and record.get("status") in ("draft_created", "baseline_seeded"):
            if record.get("fingerprint") != group["fingerprint"]:
                return "content_changed"
            return "draft_pending"
    wanted = clean_subject(group["subject"])
    hits = existing.get(wanted, {})
    sent = hits.get("already_sent") or []
    if any(item.get("source_key") == key for item in sent):
        return "already_sent"
    drafts = hits.get("draft_pending") or []
    if drafts:
        return "draft_pending"
    if sent:
        return "already_sent"
    return ""


def set_draft_recipients(draft, resolved: dict) -> None:
    while int(draft.Recipients.Count) > 0:
        draft.Recipients.Remove(1)
    for target_type, items in ((1, resolved["to"]), (2, resolved["cc"])):
        for item in items:
            recipient = draft.Recipients.Add(item["email"])
            recipient.Type = target_type
            if not recipient.Resolve():
                raise NeedsAttention(f"草稿收件人无法解析：{item['formatted']}")
    if not draft.Recipients.ResolveAll():
        raise NeedsAttention("草稿存在未解析的收件人，未保存")


def set_source_properties(draft, group: dict) -> None:
    values = {
        om.SOURCE_KEY_PROP: group["source_key"],
        om.SOURCE_RECEIVED_PROP: group["launch_date"],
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


def save_draft(ns, group: dict, body: str, resolved: dict) -> dict:
    drafts = om.get_folder(ns, "drafts")
    draft = drafts.Items.Add(0)  # olMailItem
    try:
        draft.Subject = group["subject"]
        set_draft_recipients(draft, resolved)
        draft.HTMLBody = body
        draft.Save()
        set_source_properties(draft, group)
        draft.Save()
        return {
            "entry_id": str(om.prop(draft, "EntryID", "")),
            "store_id": str(om.prop(draft.Parent, "StoreID", "") or ""),
            "subject": str(om.prop(draft, "Subject", "")),
            "to": "; ".join(item["formatted"] for item in resolved["to"]),
            "cc": "; ".join(item["formatted"] for item in resolved["cc"]),
            "saved": True,
            "sent": False,
        }
    finally:
        draft = None

# --------------------------------------------------------------------------- #
# 状态记录 / 主流程
# --------------------------------------------------------------------------- #
SAFETY_NOTE = "只写 Outlook 草稿箱；不发送、不删除任何邮件或草稿、不写飞书"


def safety_payload(mode: str) -> dict:
    return {
        "mode": mode,
        "draft_only": True,
        "send_called": False,
        "delete_called": False,
        "mail_moved": False,
        "feishu_write": False,
        "feishu_profile": LARK_PROFILE,
        "note": SAFETY_NOTE,
    }


def collect(game_filter: str = "") -> dict:
    """读表 -> 归一化 -> 按游戏+上线日聚合。表结构漂移时在这里就停下。"""
    fields = field_list()
    records, table = read_records()
    ka_map = load_ka_map()
    rows = [normalize_record(record, ka_map) for record in records]
    groups, placeholder, invalid = build_groups(rows, ka_map)
    if game_filter.strip():
        want = game_filter.strip()
        groups = [group for group in groups if want in group["game"]]
        if not groups:
            raise NeedsAttention(f"表里没有匹配“{want}”的特殊资源申请行；确认游戏名后再跑")
    return {
        "fields": fields,
        "table": table,
        "ka_map": ka_map,
        "groups": groups,
        "placeholder": placeholder,
        "invalid": invalid,
    }


def _norm_game(name) -> str:
    # 归一化游戏名：全角/半角冒号、括号、空格差异不应让忽略名单失效
    text = str(name or "").strip().lower()
    for ch in ("：", ":", " ", "　", "·", "-", "_", "（", "）", "(", ")"):
        text = text.replace(ch, "")
    return text


def ignored_map(state: dict) -> dict:
    ignored = state.get("ignored")
    return ignored if isinstance(ignored, dict) else {}


def match_ignored(game, state: dict) -> str:
    want = _norm_game(game)
    if not want:
        return ""
    for key in ignored_map(state):
        name = _norm_game(key)
        if not name:
            continue
        if name == want:
            return key
        if min(len(name), len(want)) >= 2 and (name in want or want in name):
            return key
    return ""


def ignored_keys_like(want: str, state: dict) -> list:
    want_n = _norm_game(want)
    if not want_n:
        return []
    exact = [k for k in ignored_map(state) if _norm_game(k) == want_n]
    if exact:
        return exact
    return [
        k for k in ignored_map(state)
        if min(len(_norm_game(k)), len(want_n)) >= 2
        and (want_n in _norm_game(k) or _norm_game(k) in want_n)
    ]


def decide(group: dict, state: dict, existing: dict, force: bool) -> str:
    if match_ignored(group.get("game", ""), state):
        return "ignored"
    if group["blocking"]:
        return "needs_attention"
    if force:
        hits = existing.get(clean_subject(group["subject"]), {})
        if hits.get("already_sent"):
            return "already_sent"
        if hits.get("draft_pending"):
            return "draft_pending"
        return ""
    return match_existing(group, state, existing)


def group_view(group: dict, decision: str, body_info: dict | None = None) -> dict:
    view = {
        "game": group["game"],
        "subject": group["subject"],
        "launch_date": group["launch_date"],
        "launch_text": f'{group["month"]}月{group["day"]}日',
        "ka_group": group["ka_group"],
        "row_count": group["row_count"],
        "records": group["records"],
        "source_key": group["source_key"],
        "fingerprint": group["fingerprint"],
        "decision": decision,
        "warnings": group["warnings"],
        "unknown_cms": group["unknown_cms"],
        "first_line": group["body_text"],
    }
    if body_info:
        view["columns"] = body_info["columns"]
        view["optional_columns"] = body_info["optional_columns"]
        view["always_columns"] = body_info["always_columns"]
        view["cm_in_body"] = body_info["cm_in_body"]
    return view


def record_entry(state: dict, group: dict, status: str, draft: dict | None = None) -> None:
    entry = {
        "source_key": group["source_key"],
        "fingerprint": group["fingerprint"],
        "status": status,
        "subject": group["subject"],
        "game": group["game"],
        "launch_date": group["launch_date"],
        "row_count": group["row_count"],
        "records": group["records"],
        "ka_group": group["ka_group"],
        "decided_at": now_iso(),
    }
    if draft:
        entry["draft"] = {
            key: draft.get(key, "")
            for key in ("entry_id", "store_id", "subject", "to", "cc", "saved", "sent")
        }
    state["entries"][group["source_key"]] = entry


def _open_outlook():
    try:
        app = om.get_outlook()
        ns = om.get_ns(app)
    except SystemExit as exc:
        raise NeedsAttention(f"无法连接 Outlook：{exc}；请先打开本机 Outlook 再跑") from exc
    except Exception as exc:
        raise NeedsAttention(f"无法连接 Outlook：{type(exc).__name__}: {exc}；请先打开本机 Outlook 再跑") from exc
    return ns


def cmd_generate(args) -> int:
    mode = args.mode
    payload = {
        "category": CATEGORY_KEY,
        "run_mode": mode,
        "status": "",
        "source": {"feishu_url": FEISHU_URL, "table_id": TABLE_ID, "view_id": VIEW_ID},
        "generated_at": now_iso(),
        "safety": safety_payload(mode),
        "groups": [],
        "skipped": [],
        "ignored": [],
        "attention": [],
        "drafts": [],
        "skipped_rows": [],
        "warnings": [],
    }
    try:
        data = collect(args.game)
        state = load_state()
    except NeedsAttention as exc:
        payload["status"] = "needs_attention"
        payload["reason"] = str(exc)
        json_print(payload)
        return 2
    except Exception as exc:
        payload["status"] = "error"
        payload["error"] = f"{type(exc).__name__}: {exc}"
        json_print(payload)
        return 3

    payload["table"] = data["table"]
    payload["skipped_rows"] = data["invalid"] + data["placeholder"]
    groups = data["groups"]
    if not groups:
        payload["status"] = "no_candidate"
        payload["reason"] = "特殊资源申请表当前没有可识别的申请行（只有占位空行）"
        json_print(payload)
        return 0

    existing: dict = {}
    if mode in ("preview", "draft"):
        try:
            ns = _open_outlook()
        except NeedsAttention as exc:
            payload["status"] = "needs_attention" if mode == "preview" else "error"
            payload["reason"] = str(exc)
            json_print(payload)
            return 2 if mode == "preview" else 3
        try:
            existing = scan_existing_mail(ns)
        except Exception as exc:
            payload["warnings"].append(f"扫描邮箱历史邮件失败，仅用本地状态去重：{type(exc).__name__}: {exc}")

    new_groups: list[dict] = []
    changed: list[dict] = []
    for group in groups:
        decision = decide(group, state, existing, args.force)
        body_info = None
        if decision not in ("needs_attention", "ignored"):
            try:
                _, body_info = build_body(group)
            except NeedsAttention as exc:
                payload["attention"].append({
                    "game": group["game"],
                    "subject": group["subject"],
                    "decision": "needs_attention",
                    "unknown_cms": group["unknown_cms"],
                    "warnings": group["warnings"],
                    "reason": str(exc),
                })
                continue
        view = group_view(group, decision, body_info)
        if decision == "":
            new_groups.append(group)
            payload["groups"].append(view)
        elif decision == "content_changed":
            changed.append(group)
            payload["attention"].append(view)
        elif decision == "needs_attention":
            payload["attention"].append(view)
        elif decision == "ignored":
            info = ignored_map(state).get(match_ignored(group["game"], state), {})
            if isinstance(info, dict):
                view["ignore_reason"] = info.get("reason", "")
                view["ignored_at"] = info.get("ignored_at", "")
            payload["skipped"].append(view)
            payload["ignored"].append(view)
        else:
            payload["skipped"].append(view)

    if mode == "baseline":
        seeded = 0
        for group in new_groups:
            record_entry(state, group, "baseline_seeded")
            seeded += 1
        if seeded:
            state["last_run_at"] = now_iso()
            save_state(state)
        payload["status"] = "baseline_seeded" if seeded else "no_candidate"
        payload["seeded"] = seeded
        payload["note"] = "基线只写本地状态文件，没有打开 Outlook，也没有创建任何邮件"
        json_print(payload)
        return 0

    if mode in ("status", "preview"):
        payload["status"] = "new_pending" if new_groups else (
            "needs_attention" if (payload["attention"] or changed) else "no_candidate"
        )
        if payload["attention"] or changed:
            payload["status"] = "needs_attention" if not new_groups else payload["status"]
        json_print(payload)
        return 0

    # draft 模式：只给“新申请”落草稿
    if not new_groups:
        if payload["attention"] or changed:
            payload["status"] = "needs_attention"
            payload["reason"] = "本轮没有可直接落草稿的新申请；有需要人工确认的行"
            json_print(payload)
            return 2
        payload["status"] = "no_candidate"
        payload["reason"] = "特殊资源申请表没有新的申请行（已有草稿或已发送的行不会重复建草稿）"
        if payload["ignored"]:
            payload["reason"] += "；已按忽略名单跳过：" + "、".join(
                str(item.get("game", "")) for item in payload["ignored"]
            )
        json_print(payload)
        return 0

    ns = _open_outlook()
    resolved = resolve_participants(ns)
    payload["recipients"] = {
        "to": [item["formatted"] for item in resolved["to"]],
        "cc": [item["formatted"] for item in resolved["cc"]],
    }
    created = []
    for group in new_groups:
        try:
            body, _ = build_body(group)
        except NeedsAttention as exc:
            payload["attention"].append({
                "game": group["game"], "subject": group["subject"],
                "decision": "needs_attention", "reason": str(exc),
            })
            continue
        try:
            draft = save_draft(ns, group, body, resolved)
        except Exception as exc:
            payload["status"] = "error"
            payload["error"] = f"创建草稿失败：{type(exc).__name__}: {exc}"
            payload["drafts"] = created
            payload["note"] = "已创建的草稿保留在草稿箱，未删除；本轮停止，请人工检查"
            json_print(payload)
            return 3
        record_entry(state, group, "draft_created", draft)
        state["last_run_at"] = now_iso()
        save_state(state)
        created.append({
            "game": group["game"],
            "subject": draft["subject"],
            "to": draft["to"],
            "cc": draft["cc"],
            "row_count": group["row_count"],
            "records": group["records"],
            "ka_group": group["ka_group"],
            "launch_text": f'{group["month"]}月{group["day"]}日',
            "first_line": group["body_text"],
            "warnings": group["warnings"],
            "entry_id": draft["entry_id"],
            "sent": False,
        })
        payload["drafts"] = created
    payload["created"] = len(created)
    if not created:
        payload["status"] = "needs_attention"
        payload["reason"] = "本轮未生成任何草稿：所有新申请行都有需要先确认的问题"
        json_print(payload)
        return 2
    payload["status"] = "draft_created"
    if payload["attention"]:
        payload["warnings"].append("同时有需要人工确认的行，见 attention")
    json_print(payload)
    return 0


def cmd_ignore(args) -> int:
    state = load_state()
    payload = {
        "category": CATEGORY_KEY,
        "run_mode": "ignore",
        "status": "ok",
        "generated_at": now_iso(),
        "safety": safety_payload("ignore"),
        "ignored": [],
        "removed": [],
        "warnings": [],
    }

    if args.list:
        for key, info in ignored_map(state).items():
            row = {"game": key}
            if isinstance(info, dict):
                row.update(info)
            payload["ignored"].append(row)
        payload["note"] = "只读取本地状态文件；没有创建、修改或删除任何 Outlook 邮件，也没有写飞书"
        json_print(payload)
        return 0

    if args.unignore.strip():
        keys = ignored_keys_like(args.unignore, state)
        if not keys:
            payload["status"] = "not_found"
            payload["reason"] = "忽略名单里没有包含“" + args.unignore + "”的条目，未做任何改动"
            json_print(payload)
            return 2
        bucket = state.setdefault("ignored", {})
        for key in keys:
            row = bucket.pop(key, None)
            dropped = {"game": key}
            if isinstance(row, dict):
                dropped.update(row)
            payload["removed"].append(dropped)
        state["last_run_at"] = now_iso()
        save_state(state)
        payload["status"] = "unignored"
        payload["note"] = "已从忽略名单移除，之后巡查会重新评估这些行；没有创建、修改或删除任何 Outlook 邮件"
        json_print(payload)
        return 0

    want = args.game.strip()
    if not want:
        payload["status"] = "needs_attention"
        payload["reason"] = "需要 --game 游戏名，或使用 --list / --unignore"
        payload["usage"] = [
            "ignore --list",
            "ignore --game 游戏名 --reason 原因",
            "ignore --unignore 游戏名",
        ]
        json_print(payload)
        return 2

    fields = ["game", "source_key", "fingerprint", "launch_date",
              "ka_group", "subject", "row_count", "records"]
    targets = []
    try:
        for group in collect(want)["groups"]:
            targets.append({k: group.get(k) for k in fields})
    except Exception as exc:
        payload["warnings"].append("读取飞书表失败，改用本地状态记录：" + str(exc))

    if not targets:
        want_n = _norm_game(want)
        for info in state.get("entries", {}).values():
            if not isinstance(info, dict):
                continue
            name_n = _norm_game(info.get("game", ""))
            if not name_n:
                continue
            if name_n == want_n or (
                min(len(name_n), len(want_n)) >= 2
                and (want_n in name_n or name_n in want_n)
            ):
                targets.append({k: info.get(k) for k in fields})

    if not targets:
        payload["status"] = "not_found"
        payload["reason"] = "表里和本地状态里都找不到投放产品包含“" + want + "”的行，不猜游戏名"
        json_print(payload)
        return 2

    bucket = state.setdefault("ignored", {})
    merged = {}
    for row in targets:
        game = row.get("game") or want
        item = merged.get(game)
        if item is None:
            item = {
                "game": game,
                "source_keys": [],
                "records": [],
                "launch_date": row.get("launch_date") or "",
                "ka_group": row.get("ka_group") or "",
                "subject": row.get("subject") or "",
                "reason": args.reason.strip() or "用户指示忽略",
                "ignored_at": now_iso(),
            }
            merged[game] = item
        if row.get("source_key") and row["source_key"] not in item["source_keys"]:
            item["source_keys"].append(row["source_key"])
        for rec in row.get("records") or []:
            if rec not in item["records"]:
                item["records"].append(rec)

    for game, item in merged.items():
        bucket[game] = item
        payload["ignored"].append(item)

    state["last_run_at"] = now_iso()
    save_state(state)
    payload["status"] = "ignored"
    payload["note"] = "只写本地状态文件；没有创建、修改或删除任何 Outlook 邮件，也没有写飞书"
    json_print(payload)
    return 0


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="special_resource_apply.py",
        description="特殊资源申请巡查：只生成 Outlook 草稿，绝不发送",
    )
    sub = parser.add_subparsers(dest="command", required=True)
    gen = sub.add_parser("generate", help="巡查并生成草稿")
    gen.add_argument("--mode", choices=["status", "preview", "draft", "baseline"], default="status")
    gen.add_argument("--game", default="", help="只处理投放产品包含该词的行，便于人工核对")
    gen.add_argument("--force", action="store_true", help="忽略本地状态；仍不会重复已发送/已有草稿的主题")
    gen.set_defaults(func=cmd_generate)
    ign = sub.add_parser("ignore", help="维护永久忽略名单（只改本地状态文件）")
    ign.add_argument("--game", default="", help="要忽略的投放产品，支持部分匹配")
    ign.add_argument("--reason", default="用户指示忽略", help="忽略原因，写进状态文件")
    ign.add_argument("--list", action="store_true", help="只看当前忽略名单")
    ign.add_argument("--unignore", default="", help="从忽略名单移除（支持部分匹配）")
    ign.set_defaults(func=cmd_ignore)
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
