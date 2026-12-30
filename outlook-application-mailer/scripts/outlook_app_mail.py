#!/usr/bin/env python3
"""Outlook 申请邮件中转助手.

流程: 关键词 -> 在Self(self@example.com)邮箱里定位原始申请邮件 -> 解析申请人(发件人) ->
      按「申请类别」模板生成中转申请邮件。默认只预览，绝不自动发送。

子命令:
  find   按关键词搜索邮箱（默认收件箱），输出候选项并写入缓存
  show   查看某一封原邮件全文
  relay  依据原邮件 + 类别模板生成待发邮件（preview / draft / send）
  who    单独解析某封邮件的申请人地址（调试用）
  list   列出已配置的申请类别

依赖: python -m pip install pywin32 ; 且 Outlook 必须保持运行
"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import os
import re
import sys
import tempfile
from contextlib import redirect_stdout
from datetime import datetime, timedelta
from pathlib import Path

try:
    import win32com.client  # type: ignore
except Exception:  # pragma: no cover
    win32com = None

try:
    sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
    sys.stderr.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
except Exception:
    pass

SKILL_DIR = Path(__file__).resolve().parent.parent
APPLICANTS_FILE = SKILL_DIR / "references" / "applicants.json"
CACHE_DIR = Path(tempfile.gettempdir()) / "outlook_app_mail"
CACHE_FILE = CACHE_DIR / "last_find.json"

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))
try:
    from search_opt_attachment import (
        ATTACHMENT_NAME as SEARCH_OPT_ATTACHMENT_NAME,
        build_search_opt_attachment,
    )
except Exception:  # pragma: no cover
    SEARCH_OPT_ATTACHMENT_NAME = "搜索词和联想词导入模板-移动端.xls"
    build_search_opt_attachment = None
try:
    from push_material_sync import (
        build_push_html,
        extract_push_materials,
        parse_push_fields,
    )
except Exception:  # pragma: no cover
    build_push_html = None
    extract_push_materials = None
    parse_push_fields = None
SIGNATURES_DIR = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Signatures"
DEFAULT_SIGNATURE_HTML = "Self (self@example.com).htm"
DEFAULT_SIGNATURE_TEXT = "Self (self@example.com).txt"
ADDR_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
INLINE_RE = re.compile(r"^(image\d*|outlook-[a-z0-9]+)\.(png|jpe?g|gif|bmp)$", re.I)
SOURCE_KEY_PROP = "CodexSourceKey"
SOURCE_RECEIVED_PROP = "CodexSourceReceived"
SOURCE_CATEGORY_PROP = "CodexSourceCategory"
DAILY_SEARCH_KEYWORDS = ("搜索优化", "搜索词优化", "联想词优化", "移动搜索词优化")

# --------------------------------------------------------------------------- #
# 申请类别配置
# --------------------------------------------------------------------------- #
# to / cc         收件人、抄送人（不含申请人）
# cc_sender       True = 自动把原邮件发件人(申请人)加入抄送
# subject_tpl     主题模板，{subject}=原主题（已去转发前缀）
# body_mode       forward=沿用原正文（可换称呼）；template=用 body_tpl 另写
# attachments     carry=携带原附件；none=不带
# configured      False = 收件人/模板尚未定稿，relay 拒绝生成
CATEGORIES: dict[str, dict] = {
    "search-optimization": {
        "label": "搜索优化申请",
        "aliases": ["搜索优化", "搜索优化申请", "搜索词优化", "联想词优化", "移动搜索词优化"],
        "to": ["Contact-03 <user-03@example.com>"],
        "cc": [
            "Contact-19 <user-19@example.com>",
            "Contact-16 <user-16@example.com>",
        ],
        "cc_sender": True,
        "subject_tpl": "转发：{subject}",
        "body_mode": "forward",
        "attachments": "carry",
        "attachment_exclude_extensions": [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"],
        "attachment_exclude_reason": "搜索优化只保留搜索词章节，已排除原邮件搜索banner图片",
        "configured": True,
        "default_greeting": "Contact-03",
        "greeting_suffix": "，",
        "greeting_allow_bare": True,
        "cc_original_recipients": True,
        "body_prefix": "申请搜索词和联想词搜索优化，辛苦支持，详细见附件。",
        "search_opt_attachment": True,
        "extract_section": {
            "start": ["新增搜索优化需求", "搜索优化需求"],
            "strip_start_text": True,
            "end_regexes": [
                r"^\s*(?:\d+\s*[、.．]\s*)?搜索\s*banner\s*申请",
                r"^\s*发件人\s*[:：]", r"^\s*From\s*[:：]",
                r"^\s*_{5,}\s*$", r"^\s*-{5,}\s*$",
                r"^\s*Best\s+Regards", r"^\s*Regards\b", r"^\s*Thanks\s*(and|&)?\s*Regards",
                r"^\s*此致", r"^\s*顺颂商祺", r"^\s*顺祝商祺", r"^\s*祝好",
                r"^\s*本电邮及其附件为保密信息", r"^\s*Confidential",
            ],
            "strip_inline_regexes": [
                r"（\s*搜索\s*(?:<[^>]+>\s*)*banner\s*(?:<[^>]+>\s*)*图\s*见\s*附件\s*）",
                r"（\s*搜索\s*banner\s*图见附件\s*）",
            ],
        },
        "notes": "原邮件发件人=申请提出人，必须进抄送；合并邮件只保留搜索词/联想词优化章节，banner章节、banner提示和banner图片均删除；非图片附件（如搜索词&联想词移动端-*.xls）原样携带。",
    },
    "search-banner": {
        "label": "搜索banner申请",
        "aliases": ["搜索banner", "搜索 banner", "banner", "banner申请"],
        "to": ["Contact-03 <user-03@example.com>"],
        "cc": [
            "Contact-19 <user-19@example.com>",
            "Contact-16 <user-16@example.com>",
        ],
        "cc_sender": True,
        "subject_tpl": "转发：{subject}",
        "body_mode": "forward",
        "attachments": "carry",
        "configured": True,
        "default_greeting": "Contact-03",
        "greeting_suffix": "，",
        "greeting_allow_bare": True,
        "cc_original_recipients": True,
        "extract_section": {
            "start": "申请以下搜索词结果下配置搜索",
            "end_regexes": [
                r"^\s*发件人\s*[:：]", r"^\s*From\s*[:：]",
                r"^\s*_{5,}\s*$", r"^\s*-{5,}\s*$",
                r"^\s*Best\s+Regards", r"^\s*Regards\b", r"^\s*Thanks\s*(and|&)?\s*Regards",
                r"^\s*此致", r"^\s*顺颂商祺", r"^\s*顺祝商祺", r"^\s*祝好",
                r"^\s*本电邮及其附件为保密信息", r"^\s*Confidential",
            ],
        },
        "notes": "原邮件发件人=申请提出人，进抄送；原邮件里申请人带的其他人也一并进抄送（cc_original_recipients）；banner 图片（jpg/png）原样携带，跳过签名内嵌图。原正文称呼多为「Self」，靠 greeting_allow_bare 替换。",
    },
    "special-resource": {
        "label": "特殊资源申请", "aliases": ["特殊资源", "特殊资源申请"],
        "to": [], "cc": [], "cc_sender": True, "subject_tpl": "转发：{subject}",
        "body_mode": "forward", "attachments": "carry", "configured": False, "notes": "待共建。",
    },
    "mobile-noti": {
        "label": "移动端noti申请",
        "aliases": ["移动端noti", "移动noti", "noti", "notify", "noti申请", "noti物料同步"],
        "to": ["Contact-03 <user-03@example.com>"],
        "cc": [
            "Contact-19 <user-19@example.com>",
            "Contact-16 <user-16@example.com>",
        ],
        "cc_sender": True,
        "subject_tpl": "转发：{subject}",
        "body_mode": "forward",
        "attachments": "carry",
        "configured": True,
        "default_greeting": "Contact-03",
        "greeting_suffix": "，",
        "greeting_allow_bare": True,
        "greeting_prepend": True,
        "cc_original_recipients": True,
        "body_prefix": "届时请按照如下物料配置noti，辛苦支持。",
        "notes": "原邮件发件人=申请提出人，进抄送；原邮件里申请人带的其他人也一并进抄送（cc_original_recipients）；保留原邮件正文（含物料表格）。",
    },
    "material-sync": {
        "label": "物料同步", "aliases": ["物料同步"],
        "to": [], "cc": [], "cc_sender": True, "subject_tpl": "转发：{subject}",
        "body_mode": "forward", "attachments": "carry", "configured": False, "notes": "待共建。",
    },
    "push-material-sync": {
        "label": "PUSH申请+物料同步",
        "aliases": [
            "push申请", "push+物料同步", "push物料同步", "推送申请",
            "push申请+物料同步", "push申请 + 物料同步", "push 申请 + 物料同步",
            "PUSH申请 + 物料同步", "PUSH申请＋物料同步",
        ],
        "to": ["Contact-01 <user-01@example.com>"],
        "cc": [
            "Contact-19 <user-19@example.com>",
            "Contact-20 | Contact-20 <user-20@example.com>",
            "Contact-04 | Contact-04 <user-04@example.com>",
            "Contact-12 <user-12@example.com>",
            "Contact-06 <user-06@example.com>",
            "Contact-07 <user-07@example.com>",
            "Contact-05 <user-05@example.com>",
            "Contact-15 <user-15@example.com>",
            "Contact-14 <user-14@example.com>",
        ],
        "cc_sender": True,
        "cc_original_recipients": False,
        "subject_tpl": "{subject}",
        "body_mode": "push",
        "attachments": "push_material",
        "configured": True,
        "default_greeting": "Contact-01",
        "greeting_suffix": "，",
        "greeting_allow_bare": True,
        "greeting_prepend": True,
        "notes": "按已发送邮件《Game-A》PUSH申请+物料同步定稿：收件人 Contact-01；抄送沿用该模板并追加申请人及原邮件其他收件人；正文按成品重建为六列表格并移除原申请人签名/历史链；主题为《游戏名》PUSH申请+物料同步；从原邮件 ZIP 中提取 push首页弹窗大图700_300.png 和 push icon70_70.png 作为正式附件，不带原 ZIP、签名图或历史图；缺失业务值保留【待补充】并告警。",
    },
    "monthly-budget": {
        "label": "月度代金券预算统计",
        "aliases": ["月度代金券预算", "代金券预算", "月度预算", "预算统计", "预算申请"],
        "to": [], "cc": [], "cc_sender": True, "subject_tpl": "转发：{subject}",
        "body_mode": "forward", "attachments": "carry", "configured": False,
        "notes": "不是通用 relay 类别；请使用专用脚本 scripts/monthly_coupon_budget.py。",
    },
    "monthly-refund": {
        "label": "月度退款核减邮件", "aliases": ["退款核减", "月度退款", "退款核减邮件"],
        "to": [], "cc": [], "cc_sender": True, "subject_tpl": "转发：{subject}",
        "body_mode": "forward", "attachments": "carry", "configured": False, "notes": "不是通用 relay 类别；请使用专用脚本 scripts/monthly_refund.py。",
    },
}

ALIAS_TO_KEY: dict[str, str] = {k.lower(): k for k in CATEGORIES}
for _k, _v in CATEGORIES.items():
    ALIAS_TO_KEY[_v["label"].lower()] = _k
    for _a in _v.get("aliases", []):
        ALIAS_TO_KEY[_a.lower()] = _k

FOLDER_IDS = {"inbox": 6, "sent": 5, "drafts": 16}
FOLDER_CN = {"inbox": "收件箱", "sent": "已发送邮件", "drafts": "草稿"}


# --------------------------------------------------------------------------- #
# COM helpers
# --------------------------------------------------------------------------- #
def get_outlook():
    """优先附着到正在运行的 Outlook，避免另起实例后留下失效的 RPC 连接。"""
    if win32com is None:
        raise SystemExit("缺少 pywin32，请先执行: python -m pip install pywin32")
    try:
        return win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        pass
    return win32com.client.Dispatch("Outlook.Application")


def get_ns(app):
    return app.GetNamespace("MAPI")


def get_folder(ns, kind: str):
    if kind in FOLDER_IDS:
        try:
            return ns.GetDefaultFolder(FOLDER_IDS[kind])
        except Exception:
            pass
    want = FOLDER_CN.get(kind, kind)
    root = ns.GetDefaultFolder(6).Parent
    for i in range(1, root.Folders.Count + 1):
        f = root.Folders.Item(i)
        if f.Name == want:
            return f
    raise SystemExit(f"找不到文件夹: {kind}")


def prop(obj, name, default=""):
    try:
        v = getattr(obj, name, default)
        return "" if v is None else v
    except Exception:
        return default


def get_by_id(ns, entry_id: str, store_id: str = ""):
    if store_id:
        try:
            store = ns.GetStoreFromID(store_id)
            if store is not None:
                return store.GetItemFromID(entry_id)
        except Exception:
            pass
    return ns.GetItemFromID(entry_id)


def recipient_smtp_list(msg) -> list[tuple[str, str]]:
    """返回原邮件 收件人+抄送 的 (display_name, smtp) 列表。"""
    out: list[tuple[str, str]] = []
    try:
        recips = msg.Recipients
        n = int(recips.Count)
    except Exception:
        return out
    for i in range(1, n + 1):
        try:
            r = recips.Item(i)
        except Exception:
            continue
        name = str(prop(r, "Name", "") or "")
        addr = ""
        try:
            addr = exchange_user_smtp(r.AddressEntry)
        except Exception:
            addr = ""
        if not addr:
            raw = str(prop(r, "Address", "") or "")
            if "@" in raw:
                addr = raw
        if addr:
            out.append((name, addr))
    return out


def addr_of(s: str) -> str:
    """从 "Name <a@b>" 或 "a@b" 里取出纯邮箱。"""
    if not s:
        return ""
    m = re.search(r"<([^<>]+)>", s)
    return (m.group(1) if m else s).strip()


def exchange_user_smtp(entry) -> str:
    """AddressEntry -> SMTP（Exchange 用户可取到 PrimarySmtpAddress）。"""
    if entry is None:
        return ""
    try:
        if entry.AddressEntryUserType == 0:  # olExchangeUserAddressEntry
            eu = entry.GetExchangeUser()
            if eu is not None:
                a = str(prop(eu, "PrimarySmtpAddress", "") or "")
                if "@" in a:
                    return a
    except Exception:
        pass
    try:
        a = str(prop(entry, "Address", "") or "")
        if "@" in a:
            return a
    except Exception:
        pass
    return ""


def direct_smtp(msg) -> str:
    """只依赖这一封邮件本身能拿到的 SMTP。"""
    raw = str(prop(msg, "SenderEmailAddress", "") or "")
    if "@" in raw:
        return raw
    try:
        return exchange_user_smtp(msg.Sender)
    except Exception:
        return ""


# --------------------------------------------------------------------------- #
# 申请人地址解析（分层兜底）
# --------------------------------------------------------------------------- #
def load_applicants() -> dict:
    if APPLICANTS_FILE.exists():
        try:
            return json.loads(APPLICANTS_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_applicant(name: str, email: str) -> None:
    if not name or not email:
        return
    data = load_applicants()
    data[name] = email
    APPLICANTS_FILE.parent.mkdir(parents=True, exist_ok=True)
    APPLICANTS_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2, sort_keys=True), encoding="utf-8")


def derive_localpart_candidates(sender_name: str) -> list[str]:
    """本组织规律: 「名 名2 姓」-> 姓+名2  (Contact-11 -> user-11)。"""
    toks = [t for t in re.split(r"\s+", (sender_name or "").strip()) if t]
    out: list[str] = []
    if len(toks) >= 3:
        out.append((toks[-1] + toks[-2]).lower())
        out.append((toks[-1] + toks[0]).lower())
    elif len(toks) == 2:
        out.append((toks[1] + toks[0]).lower())
    return [c for c in dict.fromkeys(out) if c]


def scan_sender_body_addresses(ns, sender_name: str, limit: int = 40) -> dict[str, int]:
    """扫描同一发件人近期邮件正文，统计出现的 @example.com 地址（签名/收件人列表常有真实地址）。"""
    pool: dict[str, int] = {}
    if not sender_name:
        return pool
    try:
        items = get_folder(ns, "inbox").Items
        items.Sort("[ReceivedTime]", True)
    except Exception:
        return pool
    scanned = 0
    for i in range(1, items.Count + 1):
        if scanned >= limit:
            break
        try:
            m = items.Item(i)
            if str(prop(m, "SenderName", "")) != sender_name:
                continue
            scanned += 1
            body = str(prop(m, "Body", "") or "")[:8000]
        except Exception:
            continue
        for a in ADDR_RE.findall(body):
            a = a.lower()
            if a.endswith("@example.com"):
                pool[a] = pool.get(a, 0) + 1
    return pool


def resolve_applicant(ns, msg, use_heuristic: bool = False) -> dict:
    """分层解析申请人地址。启发式结果只作为 hints 线索，不自动采用。"""
    name = str(prop(msg, "SenderName", "") or "")
    result = {"name": name, "email": "", "source": "", "confidence": "none",
              "alternates": [], "hints": []}

    direct = direct_smtp(msg)
    if direct:
        result.update(email=direct, source="sender-smtp", confidence="high")
        return result

    saved = load_applicants().get(name, "")
    if saved:
        result.update(email=saved, source="applicants.json", confidence="high")
        return result

    pool = scan_sender_body_addresses(ns, name)
    if not pool:
        return result
    derived = [f"{c}@example.com" for c in derive_localpart_candidates(name)
               if f"{c}@example.com" in pool]
    ranked = [a for a, _ in sorted(pool.items(), key=lambda x: -x[1])]
    result["hints"] = derived + [a for a in ranked[:5] if a not in derived]
    result["alternates"] = result["hints"][:5]
    if use_heuristic and derived:
        result.update(email=derived[0], source="body-heuristic", confidence="medium")
    return result


# --------------------------------------------------------------------------- #
# 已处理 / 未处理 判定
# --------------------------------------------------------------------------- #
REPLY_PREFIX_RE = re.compile(r"^\s*(回复|答复|回覆|Re|RE|RE\d+|Fw|FW|Fwd|FWD)\s*[:：]", re.I)


def subject_hits(folder, needle: str, limit: int = 0) -> list:
    """只在主题里匹配，比全文搜索快很多。"""
    try:
        res = folder.Items.Restrict(like_sql("subject", needle))
    except Exception:
        return []
    out = []
    try:
        res.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    for i in range(1, res.Count + 1):
        try:
            m = res.Item(i)
            if needle not in str(prop(m, "Subject", "")):
                continue
            out.append(m)
        except Exception:
            continue
        if limit and len(out) >= limit:
            break
    return out


def parse_datetime_value(value) -> datetime | None:
    """把 COM 时间或字符串安全转成 datetime；异常/占位时间返回 None。"""
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    text = str(value or "").strip()
    if not text:
        return None
    text = text.split(".", 1)[0].replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y/%m/%d"):
        try:
            dt = datetime.strptime(text, fmt)
            return dt if 2000 <= dt.year <= datetime.now().year + 1 else None
        except ValueError:
            continue
    return None


def mail_activity_time(msg, kind: str = "") -> datetime | None:
    """返回邮件用于“是否晚于原申请”的时间。草稿优先最后修改时间，已发送优先 SentOn。"""
    if kind == "sent":
        attrs = ("SentOn", "ReceivedTime", "LastModificationTime", "CreationTime")
    elif kind == "drafts":
        attrs = ("LastModificationTime", "CreationTime", "ReceivedTime", "SentOn")
    else:
        attrs = ("ReceivedTime", "SentOn", "LastModificationTime", "CreationTime")
    for attr in attrs:
        dt = parse_datetime_value(prop(msg, attr, ""))
        if dt:
            return dt
    return None


def check_status(ns, subject: str, source_received: str = "") -> dict:
    """判断某封原申请邮件是否已经流转过。

    同主题申请会重复出现，因此不能只看主题：已发送/草稿/回复必须晚于本封原邮件
    的收到时间才算有效证据。脚本生成的草稿还会写入来源标识，供精确去重。
    """
    core = strip_fwd_prefix(str(subject or ""))
    source_dt = parse_datetime_value(source_received)
    out = {"core": core, "status": "未处理", "forwarded": [], "drafted": [],
           "replied": [], "replied_by_me": [], "source_received": source_received,
           "ignored_before_source": 0}
    if not core:
        out["status"] = "未知"
        return out

    for kind, bucket in (("sent", "forwarded"), ("drafts", "drafted")):
        try:
            folder = get_folder(ns, kind)
        except SystemExit:
            continue
        for m in subject_hits(folder, core):
            s = str(prop(m, "Subject", ""))
            when_dt = mail_activity_time(m, kind)
            if source_dt and (when_dt is None or when_dt < source_dt):
                out["ignored_before_source"] += 1
                continue
            when = when_dt.strftime("%Y-%m-%d %H:%M:%S") if when_dt else str(prop(m, "SentOn", "") or received_str(m))[:19]
            if REPLY_PREFIX_RE.match(s):
                # 回复件不算转发/草稿待发，单列到 replied_by_me
                out["replied_by_me"].append({
                    "subject": s,
                    "when": when,
                    "to": str(prop(m, "To", ""))[:120],
                })
                continue
            out[bucket].append({
                "subject": s,
                "when": when,
                "to": str(prop(m, "To", ""))[:120],
            })

    try:
        for m in subject_hits(get_folder(ns, "inbox"), core):
            s = str(prop(m, "Subject", ""))
            if not REPLY_PREFIX_RE.match(s):
                continue
            when_dt = mail_activity_time(m, "inbox")
            if source_dt and (when_dt is None or when_dt < source_dt):
                out["ignored_before_source"] += 1
                continue
            out["replied"].append({
                "subject": s,
                "when": when_dt.strftime("%Y-%m-%d %H:%M:%S") if when_dt else received_str(m)[:19],
                "sender": str(prop(m, "SenderName", "")),
            })
    except Exception:
        pass

    if out["forwarded"]:
        out["status"] = "已转发"
    elif out["replied"]:
        out["status"] = "已有回复"
    elif out["drafted"]:
        out["status"] = "草稿待发"
    return out


# --------------------------------------------------------------------------- #
# 邮件读取
# --------------------------------------------------------------------------- #
def attachment_info(msg) -> list[dict]:
    out = []
    try:
        atts = msg.Attachments
        for i in range(1, atts.Count + 1):
            a = atts.Item(i)
            fn = str(prop(a, "FileName", f"attachment_{i}"))
            out.append({
                "name": fn,
                "size": int(prop(a, "Size", 0) or 0),
                "likely_inline": bool(INLINE_RE.match(fn)),
            })
    except Exception:
        pass
    return out


def received_str(msg) -> str:
    try:
        return str(msg.ReceivedTime.strftime("%Y-%m-%d %H:%M:%S"))
    except Exception:
        return str(prop(msg, "ReceivedTime", ""))


def source_key_of(msg) -> str:
    """基于 StoreID + EntryID + ReceivedTime 生成稳定来源标识。"""
    raw = "|".join((
        str(prop(msg, "StoreID", "")),
        str(prop(msg, "EntryID", "")),
        received_str(msg),
    ))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]


def user_property(msg, name: str) -> str:
    try:
        up = msg.UserProperties.Find(name)
        return str(up.Value or "") if up is not None else ""
    except Exception:
        return ""


def set_source_properties(msg, src, category_key: str) -> str:
    """给生成的草稿/已发送邮件写入来源标识，供重复巡查精确去重。"""
    key = source_key_of(src)
    values = {
        SOURCE_KEY_PROP: key,
        SOURCE_RECEIVED_PROP: received_str(src),
        SOURCE_CATEGORY_PROP: category_key,
    }
    for name, value in values.items():
        try:
            up = msg.UserProperties.Find(name)
            if up is None:
                up = msg.UserProperties.Add(name, 1, False)  # olText
            up.Value = value
        except Exception:
            pass
    return key


def msg_summary(msg) -> dict:
    subject = str(prop(msg, "Subject", ""))
    return {
        "subject": subject,
        "is_reply": bool(REPLY_PREFIX_RE.match(subject)),
        "sender_name": str(prop(msg, "SenderName", "")),
        "sender_raw": str(prop(msg, "SenderEmailAddress", "")),
        "to": str(prop(msg, "To", "")),
        "cc": str(prop(msg, "CC", "")),
        "received": received_str(msg),
        "attachments": attachment_info(msg),
        "entry_id": str(prop(msg, "EntryID", "")),
        "store_id": str(prop(msg, "StoreID", "") or ""),
    }


# --------------------------------------------------------------------------- #
# find / show
# --------------------------------------------------------------------------- #
def like_sql(field: str, keyword: str) -> str:
    kw = keyword.replace("'", "''")
    return f"@SQL=\"urn:schemas:httpmail:{field}\" LIKE '%{kw}%'"


def search_folder(folder, keyword: str, limit: int) -> list:
    found: dict[str, object] = {}
    for field in ("subject", "textdescription"):
        try:
            res = folder.Items.Restrict(like_sql(field, keyword))
        except Exception:
            continue
        for i in range(1, res.Count + 1):
            try:
                m = res.Item(i)
                eid = str(prop(m, "EntryID", ""))
                if eid and eid not in found:
                    found[eid] = m
            except Exception:
                continue
            if limit and len(found) >= limit:
                break
    hits = list(found.values())
    try:
        hits.sort(key=lambda m: m.ReceivedTime, reverse=True)
    except Exception:
        pass
    return hits


def iter_scope_folders(ns, kind: str, deep: bool):
    """产出 (标签, folder)。deep=True 时连子文件夹一起递归。"""
    try:
        base = get_folder(ns, kind)
    except SystemExit:
        return
    yield kind, base
    if not deep:
        return
    stack = [(kind, base)]
    while stack:
        path, f = stack.pop()
        try:
            n = int(f.Folders.Count)
        except Exception:
            n = 0
        for i in range(1, n + 1):
            try:
                sub = f.Folders.Item(i)
            except Exception:
                continue
            label = f"{path}/{sub.Name}"
            yield label, sub
            stack.append((label, sub))


def cmd_find(args) -> int:
    ns = get_ns(get_outlook())
    scopes = {"inbox": ["inbox"], "sent": ["sent"], "drafts": ["drafts"],
              "all": ["inbox", "sent", "drafts"]}[args.scope]
    results: list[dict] = []
    for kind in scopes:
        for label, folder in iter_scope_folders(ns, kind, getattr(args, "deep", False)):
            for m in search_folder(folder, args.keyword, args.limit or 0):
                s = msg_summary(m)
                s["folder"] = label
                if args.sender and args.sender.lower() not in (s["sender_name"] + s["sender_raw"]).lower():
                    continue
                results.append(s)

    if not args.no_status:
        cap = args.status_max if args.status_max and args.status_max > 0 else len(results)
        for s in results[:cap]:
            try:
                st = check_status(ns, s["subject"], s.get("received", ""))
                s["status"] = st["status"]
                s["status_detail"] = {"forwarded": st["forwarded"], "drafted": st["drafted"],
                                      "replied": st["replied"]}
            except Exception as e:
                s["status"] = f"状态检查失败: {str(e)[:40]}"
        for s in results[cap:]:
            s["status"] = "未检查"

    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    CACHE_FILE.write_text(json.dumps(
        {"keyword": args.keyword, "scope": args.scope,
         "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "items": results},
        ensure_ascii=False, indent=2), encoding="utf-8")

    brief = []
    for i, s in enumerate(results, 1):
        brief.append({
            "ref": i,
            "received": s["received"],
            "sender": s["sender_name"],
            "subject": s["subject"],
            "is_reply": s.get("is_reply", False),
            "folder": s["folder"],
            "status": s.get("status", ""),
            "attachments": [a["name"] for a in s["attachments"]],
        })
    print(json.dumps({"keyword": args.keyword, "count": len(results), "items": brief},
                     ensure_ascii=False, indent=2))
    if not args.compact:
        print(f"\n(cache: {CACHE_FILE})", file=sys.stderr)
    return 0


def resolve_item(ns, args):
    if getattr(args, "entry_id", ""):
        return get_by_id(ns, args.entry_id, getattr(args, "store_id", "") or "")
    if not CACHE_FILE.exists():
        raise SystemExit("还没有 find 结果，请先运行 find。")
    data = json.loads(CACHE_FILE.read_text(encoding="utf-8"))
    items = data.get("items", [])
    if not items:
        raise SystemExit("缓存中没有候选项，请换关键词重新 find。")
    ref = getattr(args, "ref", None)
    if ref:
        if ref < 1 or ref > len(items):
            raise SystemExit(f"--ref {ref} 超出范围（共 {len(items)} 项）")
        it = items[ref - 1]
    elif len(items) == 1:
        it = items[0]
    else:
        print("关键词命中多封，请用 --ref 指定：", file=sys.stderr)
        for i, s in enumerate(items, 1):
            print(f"  [{i}] {s['received']} | {s['sender_name']} | {s['subject']}", file=sys.stderr)
        raise SystemExit("需要 --ref")
    return get_by_id(ns, it["entry_id"], it.get("store_id", ""))


def cmd_show(args) -> int:
    ns = get_ns(get_outlook())
    msg = resolve_item(ns, args)
    out = msg_summary(msg)
    out["applicant"] = resolve_applicant(ns, msg, use_heuristic=args.use_heuristic)
    out["status"] = check_status(ns, out["subject"], out["received"])
    out["body"] = str(prop(msg, "Body", ""))
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def cmd_who(args) -> int:
    ns = get_ns(get_outlook())
    msg = resolve_item(ns, args)
    print(json.dumps({"applicant": resolve_applicant(ns, msg, use_heuristic=args.use_heuristic),
                      "status": check_status(ns, str(prop(msg, "Subject", "")), received_str(msg))},
                     ensure_ascii=False, indent=2))
    return 0


# --------------------------------------------------------------------------- #
# relay
# --------------------------------------------------------------------------- #
GREETING_RE = re.compile(r"^\s*.{0,24}?(好|您好|你好)\s*[:：]?\s*$")
# 光秃秃的称呼（如「Self」「Contact-03」），不带「好」字。仅当类别开启 allow_bare 时使用。
BARE_GREETING_RE = re.compile(r"^\s*[\u4e00-\u9fffA-Za-z·]{2,12}\s*[:：]?\s*$")
# 原邮件开头的称呼（转发前删除），如「Self好，」「Self，」。
GREETING_STRIP_TEXT_RE = re.compile(r"^\s*[\u4e00-\u9fff·]{1,10}?(?:好|您好|你好)\s*[，,：:、]?\s*")
GREETING_STRIP_HTML_RE = re.compile(r"(>)(\s*[\u4e00-\u9fff·]{1,10}?(?:好|您好|你好))\s*[，,：:、]?\s*")
FWD_PREFIX_RE = re.compile(r"^\s*(转发|回复|答复|RE|FW|FWD|Re|Fw)\s*[:：]\s*", re.I)


def strip_fwd_prefix(subject: str) -> str:
    prev = None
    while prev != subject:
        prev = subject
        subject = FWD_PREFIX_RE.sub("", subject)
    return subject.strip()


def strip_original_greeting(body: str, fmt: str) -> str:
    """删除原邮件正文开头的对方称呼（如「Self好，」），以便转发给另一个人。"""
    if fmt == "html":
        i = body.lower().find("<body")
        head, tail = (body[:i], body[i:]) if i >= 0 else ("", body)
        tpos = tail.lower().find("<table")
        scan, rest = (tail[:tpos], tail[tpos:]) if tpos >= 0 else (tail, "")
        scan, _ = GREETING_STRIP_HTML_RE.subn(lambda m: m.group(1), scan, count=1)
        return head + scan + rest
    lines = body.split("\n")
    for i, ln in enumerate(lines[:8]):
        if not ln.strip():
            continue
        m = GREETING_STRIP_TEXT_RE.match(ln)
        if m:
            rest = ln[m.end():]
            if rest.strip():
                lines[i] = rest
            else:
                del lines[i]
        elif BARE_GREETING_RE.match(ln) and any(x.strip() for x in lines[i + 1:]):
            del lines[i]
        break
    return "\n".join(lines)


def apply_greeting(body: str, to_name: str, suffix: str = "：", allow_bare: bool = False) -> str:
    head = f"{to_name}好{suffix}"
    lines = body.split("\n")
    for i, ln in enumerate(lines[:6]):
        hit = GREETING_RE.match(ln) or (allow_bare and BARE_GREETING_RE.match(ln))
        if hit:
            lines[i] = head
            return "\n".join(lines)
    return f"{head}\n\n{body}"


def html_body_of(msg) -> str:
    return str(prop(msg, "HTMLBody", "") or "")


def choose_body(msg, fmt: str) -> tuple[str, str]:
    """返回 (format, body)。auto: 原邮件带表格就用 HTML 保真，否则用纯文本。"""
    html = html_body_of(msg)
    if fmt == "html":
        return "html", html
    if fmt == "text":
        return "text", str(prop(msg, "Body", ""))
    if "<table" in html.lower():
        return "html", html
    return "text", str(prop(msg, "Body", ""))


HTML_GREETING_RE = re.compile(r"(>)([^<>]{0,30}?(?:好|您好|你好)\s*[:：]?)(<)")
# 光秃秃的称呼（如「Self」），第一个文本节点且是纯中文/短名。
HTML_BARE_GREETING_RE = re.compile(r"(>)(\s*[\u4e00-\u9fffA-Za-z·]{2,12}\s*[:：]?\s*)(<)")


def apply_greeting_html(html: str, to_name: str, suffix: str = "：", allow_bare: bool = False) -> str:
    head_txt = f"{to_name}好{suffix}"
    idx = html.lower().find("<body")
    head, tail = (html[:idx], html[idx:]) if idx >= 0 else ("", html)
    tail, n = HTML_GREETING_RE.subn(lambda m: m.group(1) + head_txt + m.group(3), tail, count=1)
    if n == 0 and allow_bare:
        # 仅在第一个表格之前的文本里替换光秃称呼，避免误改表格单元格。
        tpos = tail.lower().find("<table")
        head_part, table_part = (tail[:tpos], tail[tpos:]) if tpos >= 0 else (tail, "")
        head_part, k = HTML_BARE_GREETING_RE.subn(lambda m: m.group(1) + head_txt + m.group(3), head_part, count=1)
        n = k
        tail = head_part + table_part
    if n == 0:
        tail = f'<div style="font-size:12pt">{head_txt}</div><br>' + tail
    return head + tail


# --- 章节裁剪：合并邮件里只取符合本类别的那一节 ------------------------------------ #
STRIP_TAGS_RE = re.compile(r"(?s)<[^>]+>")
BLOCK_TAGS = ("script", "style", "head")


def _plain(s: str) -> str:
    s = re.sub(r"(?is)<(script|style|head).*?</\1>", " ", s)
    s = STRIP_TAGS_RE.sub("", s)
    for a, b in (("&nbsp;", " "), ("&amp;", "&"), ("&lt;", "<"), ("&gt;", ">"), ("&quot;", '"'), ("&#39;", "'")):
        s = s.replace(a, b)
    return re.sub(r"\s+", " ", s).strip()


def _split_html_blocks(html: str) -> list[str]:
    """按 </p> 切块，保留每块自带的标签。"""
    out: list[str] = []
    pos = 0
    for m in re.finditer(r"(?i)</p\s*>", html):
        out.append(html[pos:m.end()])
        pos = m.end()
    if pos < len(html):
        out.append(html[pos:])
    return out


def _html_shell(html: str) -> tuple[str, str]:
    """拿到 <body> 开头的壳（含样式）与收尾标签。"""
    m = re.search(r"(?is)^(.*?<body[^>]*>)(\s*<div[^>]*>)?", html)
    if not m:
        return "<html><body>", "</body></html>"
    head = m.group(0)
    return head, "</div></body></html>"


def extract_section(body: str, fmt: str, rule: dict) -> str:
    """从原正文里只截取本类别的那一节（丢掉同封邮件里其它章节与引用历史）。找不到返回 ""。"""
    start_raw = rule.get("start", "")
    start_keys = [start_raw] if isinstance(start_raw, str) else list(start_raw or [])
    start_keys = [s for s in start_keys if s]
    end_pats = [re.compile(p, re.I) for p in rule.get("end_regexes", [])]
    strip_inline_pats = [re.compile(p, re.I | re.S) for p in rule.get("strip_inline_regexes", [])]
    drop_block_pats = [re.compile(p, re.I | re.S) for p in rule.get("drop_block_regexes", [])]
    if not start_keys:
        return ""

    if fmt == "html":
        blocks = _split_html_blocks(body)
        texts = [_plain(b) for b in blocks]
    else:
        blocks = body.splitlines()
        texts = [b.strip() for b in blocks]

    start_i = None
    start_txt = ""
    for i, tx in enumerate(texts):
        for _sk in start_keys:
            if _sk in tx:
                start_i = i
                start_txt = _sk
                break
        if start_i is not None:
            break
    if start_i is None:
        return ""

    end_i = len(blocks)
    for j in range(start_i + 1, len(blocks)):
        if any(p.search(texts[j]) for p in end_pats):
            end_i = j
            break

    kept = blocks[start_i:end_i]
    if strip_inline_pats:
        kept = [re.sub("|".join(f"(?:{p.pattern})" for p in strip_inline_pats), "", b,
                       flags=re.I | re.S) for b in kept]
    if drop_block_pats:
        kept = [b for b in kept if not any(p.search(_plain(b) if fmt == "html" else b.strip())
                                             for p in drop_block_pats)]

    if fmt == "html":
        if kept:
            first = kept[0]
            cut = first.find(start_txt)
            if cut >= 0:
                open_m = re.match(r"(?is)^(<p[^>]*>)", first)
                prefix = open_m.group(1) if open_m else ""
                if rule.get("strip_start_text"):
                    after = first[cut + len(start_txt):]
                    after = re.sub(
                        r"(?is)^\s*(?:<span[^>]*>.*?</span>\s*)*(?:<o:p[^>]*>.*?</o:p>\s*)*</p\s*>",
                        "", after, count=1,
                    )
                    first = prefix + after
                else:
                    first = prefix + first[cut:]
                opens = len(re.findall(r"(?i)<span\b", first))
                closes = len(re.findall(r"(?i)</span\s*>", first))
                if opens > closes:
                    first = first + "</span>" * (opens - closes)
                kept[0] = first
        head, tail = _html_shell(body)
        inner = "".join(k for k in kept if k.strip())
        return head + inner + tail

    lines = [ln.rstrip() for ln in kept]
    out: list[str] = []
    for ln in lines:
        if ln.strip() == "" and (not out or out[-1] == ""):
            continue
        out.append(ln)
    while out and out[-1] == "":
        out.pop()
    return "\n".join(out)


def prepend_greeting(body: str, fmt: str, to_name: str, suffix: str = "：") -> str:
    head_txt = f"{to_name}好{suffix}"
    if fmt == "html":
        m = re.search(r"(?is)^(.*?<body[^>]*>(?:\s*<div[^>]*>)?)", body)
        if m:
            return m.group(1) + f"<p class=MsoNormal>{head_txt}</p>" + body[m.end():]
        return f"<p class=MsoNormal>{head_txt}</p>" + body
    return f"{head_txt}\n\n{body.lstrip()}\n"


def apply_body_prefix(body: str, fmt: str, prefix: str) -> str:
    """在称呼之后插入类别固定正文；HTML 保持表格与签名位置不变。"""
    prefix = (prefix or "").strip()
    if not prefix:
        return body
    if fmt == "html":
        # 优先插在第一个段落（正常是「Contact-03好，」）之后；找不到段落则放在 body 开头。
        m = re.search(r"(?is)^(.*?<body[^>]*>(?:\s*<div[^>]*>)?(?:\s*<p[^>]*>.*?</p>)?)", body)
        para = f"<p class=MsoNormal>{prefix}</p>"
        if m:
            return body[:m.end()] + para + body[m.end():]
        return para + body
    body = body.lstrip("\n")
    first = body.split("\n", 1)[0] if body else ""
    if re.match(r"^\s*.{1,40}(?:好|您好|你好)\s*[，,：:]?\s*$", first):
        rest = body[len(first):].lstrip("\n")
        return first.rstrip() + "\n\n" + prefix + ("\n\n" + rest if rest else "")
    return prefix + "\n\n" + body


def _sig_path(name: str) -> Path:
    if not name:
        return Path("")
    cand = SIGNATURES_DIR / name
    if not cand.exists() and not name.lower().endswith((".htm", ".html", ".txt")):
        for ext in (".htm", ".html", ".txt"):
            if (SIGNATURES_DIR / (name + ext)).exists():
                return SIGNATURES_DIR / (name + ext)
    return cand


def load_signature(fmt: str, name: str) -> str:
    p = _sig_path(name)
    if not p or not p.exists():
        return ""
    try:
        raw = p.read_text(encoding="utf-8-sig", errors="replace")
    except Exception:
        return ""
    if fmt == "html":
        i = raw.lower().find("<div")
        return raw[i:] if i >= 0 else raw
    return re.sub(r"\n{3,}", "\n\n", raw).strip()


def append_signature(body: str, fmt: str, sig: str) -> str:
    if not sig.strip():
        return body
    if fmt == "html":
        block = f'<br><div id="user_sig_1">{sig}</div>'
        i = body.lower().rfind("</body>")
        return (body[:i] + block + body[i:]) if i >= 0 else body + block
    return body.rstrip() + "\n\n" + sig


def cmd_relay(args) -> int:
    key = ALIAS_TO_KEY.get((args.category or "").strip().lower())
    if not key:
        print("未知类别，可选：", file=sys.stderr)
        for k, v in CATEGORIES.items():
            print(f"  {k:<22} {v['label']}{'' if v['configured'] else '（未配置）'}", file=sys.stderr)
        return 2
    cfg = CATEGORIES[key]
    if not cfg["configured"]:
        raise SystemExit(f"类别「{cfg['label']}」尚未配置收件人/正文模板，无法生成。{cfg.get('notes','')}")

    app = get_outlook()
    ns = get_ns(app)
    src = resolve_item(ns, args)

    applicant = resolve_applicant(ns, src, use_heuristic=args.use_heuristic)
    if args.sender_email:
        applicant.update(email=args.sender_email, source="命令指定", confidence="high")
    if args.save_applicant and applicant["email"]:
        save_applicant(applicant["name"], applicant["email"])
        applicant["saved"] = True

    orig_subject = str(prop(src, "Subject", ""))
    subject = cfg["subject_tpl"].format(subject=strip_fwd_prefix(orig_subject))
    report_greeting = ""
    extract_note = ""
    extracted = ""
    signature_used = ""
    push_fields = None
    greeting_name = "" if args.no_greeting else (args.greeting or cfg.get("default_greeting", ""))
    suffix = cfg.get("greeting_suffix", "：")
    allow_bare = bool(cfg.get("greeting_allow_bare", False))

    body_fmt, body = choose_body(src, args.body_format)
    if args.body_file:
        body = Path(args.body_file).read_text(encoding="utf-8")
        body_fmt = "html" if args.body_file.lower().endswith((".html", ".htm")) else "text"
    elif cfg["body_mode"] == "push":
        if parse_push_fields is None or build_push_html is None:
            raise SystemExit("PUSH 模板模块 push_material_sync.py 加载失败，请先检查脚本文件。")
        overrides = {
            "game": getattr(args, "push_game", ""),
            "push_date": getattr(args, "push_date", ""),
            "package": getattr(args, "push_package", ""),
            "title": getattr(args, "push_title", ""),
            "description": getattr(args, "push_description", ""),
            "jump_target": getattr(args, "push_jump_target", ""),
            "audience_size": getattr(args, "push_audience_size", ""),
            "jump_link": getattr(args, "push_link", ""),
            "audience_id": getattr(args, "push_audience_id", ""),
            "intro": getattr(args, "push_intro", ""),
        }
        push_fields = parse_push_fields(
            html_body_of(src), str(prop(src, "Body", "")), orig_subject,
            sender_name=applicant["name"], overrides=overrides,
        )
        body_fmt = "html"
        body = build_push_html(push_fields, greeting_name, suffix)
        subject = push_fields["subject"]
        if greeting_name:
            report_greeting = f"{greeting_name}好{suffix}"
        extract_note = "已按已发送成品重建 PUSH 六列表格，删除原申请人签名和历史转发链；缺失业务值保留【待补充】并等待人工核对。"
    else:
        if cfg["body_mode"] == "template" and cfg.get("body_tpl"):
            body_fmt = "text"
            body = cfg["body_tpl"].format(subject=orig_subject, sender_name=applicant["name"],
                                          body=str(prop(src, "Body", "")))
        if greeting_name and cfg.get("strip_greeting", True):
            body = strip_original_greeting(body, body_fmt)
        if cfg.get("extract_section"):
            extracted = extract_section(body, body_fmt, cfg["extract_section"])
        if extracted.strip():
            body = extracted
            if greeting_name:
                body = prepend_greeting(body, body_fmt, greeting_name, suffix)
                report_greeting = f"{greeting_name}好{suffix}"
            extract_note = "已按类别规则从原邮件里裁剪出本节内容（丢掉了同封邮件里的其它章节与引用历史）。"
        elif greeting_name and cfg.get("greeting_prepend"):
            body = prepend_greeting(body, body_fmt, greeting_name, suffix)
            report_greeting = f"{greeting_name}好{suffix}"
        elif greeting_name:
            if body_fmt == "html":
                body = apply_greeting_html(body, greeting_name, suffix, allow_bare=allow_bare)
            else:
                body = apply_greeting(body, greeting_name, suffix, allow_bare=allow_bare)
            report_greeting = f"{greeting_name}好{suffix}"

    if cfg.get("body_prefix") and cfg["body_mode"] != "push":
        body = apply_body_prefix(body, body_fmt, cfg["body_prefix"])

    signature_used = ""
    if not getattr(args, "no_signature", False):
        sig_names = cfg.get("signature") or {"html": DEFAULT_SIGNATURE_HTML, "text": DEFAULT_SIGNATURE_TEXT}
        sig = load_signature(body_fmt, sig_names.get(body_fmt, ""))
        if sig:
            body = append_signature(body, body_fmt, sig)
            signature_used = str(_sig_path(sig_names.get(body_fmt, "")))
        else:
            sig_note = f"未找到签名文件 {sig_names.get(body_fmt, '')}（{SIGNATURES_DIR}）"

    to_list = list(cfg["to"])
    cc_list = list(cfg["cc"])
    if cfg.get("cc_sender"):
        if applicant["email"]:
            cc_list.append(f"{applicant['name']} <{applicant['email']}>" if applicant["name"] else applicant["email"])

    cc_from_original: list[dict] = []
    if cfg.get("cc_original_recipients"):
        seen = {addr_of(x).lower() for x in (to_list + cc_list)}
        seen.add("self@example.com")
        for name_, addr_ in recipient_smtp_list(src):
            low = addr_.lower()
            if low in seen:
                continue
            seen.add(low)
            cc_list.append(f"{name_} <{addr_}>" if name_ else addr_)
            cc_from_original.append({"name": name_, "email": addr_})

    report = {
        "category_key": key,
        "category": cfg["label"],
        "source_key": source_key_of(src),
        "source": {
            "subject": orig_subject,
            "sender_name": applicant["name"],
            "received": received_str(src),
            "folder_ref": args.ref,
        },
        "applicant": applicant,
        "to": to_list,
        "cc": cc_list,
        "cc_from_original": cc_from_original,
        "subject": subject,
        "attachments": [],
        "skipped_attachments": [],
        "attachment_notes": [],
        "warnings": [],
        "push_fields": None,
        "push_materials": [],
        "body_format": body_fmt,
        "greeting": report_greeting,
        "extract_note": extract_note,
        "signature": signature_used,
        "body": body,
        "mode": args.mode,
    }
    if push_fields:
        report["push_fields"] = {
            key: push_fields.get(key)
            for key in (
                "game", "push_date", "package", "title", "description",
                "jump_target", "audience_size", "jump_link", "audience_id",
                "subject", "intro",
            )
        }
        report["warnings"].extend(push_fields.get("warnings", []))
        report["attachment_notes"].extend(push_fields.get("notes", []))
    if not to_list:
        report["warnings"].append("收件人为空，禁止发送。")
    if not applicant["email"]:
        tip = f"；正文里的可疑地址线索：{applicant['hints']}" if applicant.get("hints") else ""
        report["warnings"].append(
            f"无法确定申请人「{applicant['name']}」的邮箱，抄送会缺人，**必须先问用户要地址**"
            f"（解析不出常见原因：该同事已离职）{tip}。拿到后加 --sender-email <地址> --save-applicant。"
        )
    elif applicant["confidence"] != "high":
        report["warnings"].append(
            f"申请人邮箱 {applicant['email']} 来自正文推测（{applicant['source']}），请人工确认；备选：{applicant['alternates']}"
        )
    if not body.strip():
        report["warnings"].append("正文为空。")
    if not getattr(args, "no_signature", False) and not signature_used:
        report["warnings"].append(f"未找到自己的签名文件（{SIGNATURES_DIR}），草稿不会带签名，请自行补上。")
    if cfg.get("extract_section") and not extract_note and not extracted.strip():
        report["warnings"].append("未找到本类别的章节标记，已保留原正文全文，请人工核对是否混入其它章节。")

    generated_search_opt_attachment = None
    if cfg.get("search_opt_attachment"):
        section_for_attachment = extracted if extracted.strip() else body
        if build_search_opt_attachment is None:
            report["warnings"].append("未加载 search_opt_attachment 模块，无法生成本次申请的搜索优化附件表。")
        else:
            try:
                att = build_search_opt_attachment(section_for_attachment)
            except Exception as e:
                att = {"ok": False, "warnings": [f"生成搜索优化附件表失败：{e}"], "notes": []}
            report["attachment_notes"].extend(att.get("notes", []))
            if att.get("ok"):
                generated_search_opt_attachment = att
            else:
                report["warnings"].extend(att.get("warnings", []))

    new = app.CreateItem(0)
    new.To = "; ".join(to_list)
    new.CC = "; ".join(cc_list)
    new.Subject = subject
    # 让 Outlook 立即解析收件人（Exchange 地址会显示成姓名，但实际 SMTP 已解析到）。
    try:
        new.Recipients.ResolveAll()
        resolution = []
        unresolved = []
        for r in new.Recipients:
            smtp = ""
            try:
                smtp = exchange_user_smtp(r.AddressEntry)
            except Exception:
                smtp = ""
            if not smtp:
                raw = str(prop(r, "Address", "") or "")
                smtp = raw if "@" in raw else ""
            item = {
                "type": int(prop(r, "Type", 0) or 0),
                "name": str(prop(r, "Name", "") or ""),
                "smtp": smtp,
                "resolved": bool(prop(r, "Resolved", False)),
            }
            resolution.append(item)
            if not item["resolved"]:
                unresolved.append(item["name"] or smtp or "（未知收件人）")
        report["recipient_resolution"] = resolution
        if unresolved:
            report["warnings"].append("以下收件人未解析成功，发送前请手动确认：" + "；".join(unresolved))
    except Exception as e:
        report["warnings"].append(f"收件人解析校验失败：{e}")
    if body_fmt == "html":
        new.HTMLBody = body
    else:
        new.Body = body

    if cfg["attachments"] == "carry" and not args.no_attachments:
        try:
            tmpdir = Path(tempfile.mkdtemp(prefix="appmail_att_"))
            atts = src.Attachments
            att_infos = attachment_info(src)
            excluded_exts = {str(x).lower() for x in cfg.get("attachment_exclude_extensions", [])}
            for i in range(1, atts.Count + 1):
                a = atts.Item(i)
                fn = str(prop(a, "FileName", f"attachment_{i}"))
                info = att_infos[i - 1] if i - 1 < len(att_infos) else {}
                if generated_search_opt_attachment and fn == generated_search_opt_attachment["name"]:
                    report["skipped_attachments"].append(
                        fn + "（已按本次申请另行生成同名附件，避免重复携带）")
                    continue
                if Path(fn).suffix.lower() in excluded_exts:
                    reason = cfg.get("attachment_exclude_reason", "按类别规则排除")
                    report["skipped_attachments"].append(fn + f"（{reason}）")
                    continue
                if info.get("likely_inline") and not args.keep_inline:
                    report["skipped_attachments"].append(fn + "（判定为内嵌图片）")
                    continue
                safe = re.sub(r'[\\/:*?"<>|]', "_", fn) or f"attachment_{i}"
                dest = tmpdir / safe
                a.SaveAsFile(str(dest))
                new.Attachments.Add(str(dest))
                report["attachments"].append({"name": fn, "bytes": int(dest.stat().st_size)})
        except Exception as e:
            report["warnings"].append(f"附件搬运失败: {e}")

    if cfg["attachments"] == "push_material" and not args.no_attachments:
        if extract_push_materials is None:
            report["warnings"].append("未加载 push_material_sync 模块，无法从 ZIP 提取 PUSH 正式物料。")
        else:
            try:
                tmpdir = Path(tempfile.mkdtemp(prefix="appmail_push_"))
                zip_dir = tmpdir / "source_zips"
                material_dir = tmpdir / "materials"
                zip_dir.mkdir(parents=True, exist_ok=True)
                source_zips: list[dict[str, str]] = []
                atts = src.Attachments
                att_infos = attachment_info(src)
                for i in range(1, atts.Count + 1):
                    a = atts.Item(i)
                    fn = str(prop(a, "FileName", f"attachment_{i}"))
                    info = att_infos[i - 1] if i - 1 < len(att_infos) else {}
                    if info.get("likely_inline") or INLINE_RE.match(Path(fn).name):
                        report["skipped_attachments"].append(fn + "（PUSH 不携带原签名内嵌图）")
                        continue
                    if Path(fn).suffix.lower() != ".zip":
                        report["skipped_attachments"].append(fn + "（PUSH 只从 ZIP 提取正式物料，不携带原附件）")
                        continue
                    safe = re.sub(r'[\/:*?"<>|]', "_", fn) or f"attachment_{i}.zip"
                    dest = zip_dir / safe
                    a.SaveAsFile(str(dest))
                    source_zips.append({"name": fn, "path": str(dest)})
                    report["skipped_attachments"].append(fn + "（已解包提取正式物料，不携带原 ZIP）")

                extracted = extract_push_materials(source_zips, material_dir)
                report["warnings"].extend(extracted.get("warnings", []))
                for skipped in extracted.get("skipped", []):
                    report["skipped_attachments"].append(skipped + "（PUSH 同类物料只保留一份）")
                for mat in extracted.get("attachments", []):
                    new.Attachments.Add(mat["path"])
                    item = {
                        "name": mat["name"],
                        "bytes": int(mat["bytes"]),
                        "kind": mat["kind"],
                        "from_zip": mat["from_zip"],
                        "extracted": True,
                    }
                    report["attachments"].append(item)
                    report["push_materials"].append(item)
            except Exception as e:
                report["warnings"].append(f"PUSH 物料提取失败：{e}")

    if generated_search_opt_attachment and not args.no_attachments:
        try:
            new.Attachments.Add(generated_search_opt_attachment["path"])
            report["attachments"].append({
                "name": generated_search_opt_attachment["name"],
                "bytes": generated_search_opt_attachment["bytes"],
                "generated": True,
            })
            report["generated_attachment"] = {
                "name": generated_search_opt_attachment["name"],
                "path": generated_search_opt_attachment["path"],
                "row_count": generated_search_opt_attachment["row_count"],
                "sheets": generated_search_opt_attachment.get("sheets", []),
                "columns": generated_search_opt_attachment.get("columns", []),
            }
        except Exception as e:
            report["warnings"].append(f"添加生成的搜索优化附件表失败：{e}")

    if args.mode == "preview":
        new.Close(1)  # olDiscard
        report["result"] = "仅预览，未创建任何邮件"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    if args.mode == "draft":
        report["source_key"] = set_source_properties(new, src, key)
        new.Save()
        report["draft_entry_id"] = str(prop(new, "EntryID", ""))
        report["result"] = "已保存到 Outlook 草稿箱（未发送）"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    if args.mode == "send":
        if not args.confirm:
            new.Close(1)
            raise SystemExit("发送需要显式追加 --confirm；请先把预览给用户确认。")
        if report["warnings"]:
            new.Close(1)
            raise SystemExit("存在告警，禁止发送：\n - " + "\n - ".join(report["warnings"]))
        report["source_key"] = set_source_properties(new, src, key)
        new.Send()
        report["result"] = "已通过 Outlook 发送"
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    new.Close(1)
    raise SystemExit(f"未知 mode: {args.mode}")



# --------------------------------------------------------------------------- #
# 日常搜索优化巡查
# --------------------------------------------------------------------------- #
REPLY_ONLY_RE = re.compile(r"^\s*(回复|答复|回覆|Re|RE\d*)\s*[:：]", re.I)


def is_daily_search_candidate(subject: str) -> bool:
    """判断主题是否像“日常搜索词/联想词优化”，排除 banner、季度、异常和回复。"""
    subject = str(subject or "").strip()
    low = subject.lower()
    if not subject or REPLY_ONLY_RE.match(subject) or FWD_PREFIX_RE.match(subject):
        return False
    if "banner" in low:
        return False
    if any(x in subject for x in ("季度", "年度", "异常", "汇总")):
        return False
    return any(x.lower() in low for x in DAILY_SEARCH_KEYWORDS)


def find_latest_daily_search_candidate(ns, lookback_days: int = 30) -> list[dict]:
    """递归扫描收件箱，返回时间窗内符合日常搜索优化主题的候选（新到旧）。"""
    cutoff = datetime.now() - timedelta(days=max(1, int(lookback_days)))
    found: dict[str, tuple[str, object]] = {}
    for label, folder in iter_scope_folders(ns, "inbox", True):
        # 只做一次主题搜索（不用全文搜索，也不对每个关键词重复查），随后本地精确过滤。
        for msg in subject_hits(folder, "搜索", 0):
            try:
                eid = str(prop(msg, "EntryID", ""))
                subject = str(prop(msg, "Subject", ""))
                if not eid or not is_daily_search_candidate(subject):
                    continue
                received_dt = parse_datetime_value(received_str(msg))
                if not received_dt or received_dt < cutoff:
                    continue
                if str(prop(msg, "SenderEmailAddress", "")).lower() == "self@example.com":
                    continue
                found[eid] = (label, msg)
            except Exception:
                continue
    rows = list(found.values())
    rows.sort(key=lambda row: parse_datetime_value(received_str(row[1])) or datetime.min, reverse=True)
    out = []
    for label, msg in rows:
        out.append({
            "subject": str(prop(msg, "Subject", "")),
            "received": received_str(msg),
            "sender_name": str(prop(msg, "SenderName", "")),
            "sender_raw": str(prop(msg, "SenderEmailAddress", "")),
            "folder": label,
            "entry_id": str(prop(msg, "EntryID", "")),
            "store_id": str(prop(msg, "StoreID", "")),
            "message": msg,
        })
    return out


def find_source_outgoing(ns, source) -> dict:
    """查找同一来源已经形成的已发送邮件或草稿。

    优先使用脚本写入的来源标识；旧邮件没有标识时，只有主题核心一致且
    发送/最后修改时间晚于原申请收到时间，才算已处理，避免同主题历史邮件误判。
    """
    core = strip_fwd_prefix(str(prop(source, "Subject", "")))
    source_key = source_key_of(source)
    source_dt = parse_datetime_value(received_str(source))
    result = {"status": "unprocessed", "source_key": source_key, "core": core,
              "sent": [], "drafts": [], "ignored_before_source": 0}
    for kind in ("sent", "drafts"):
        bucket = result[kind]
        for _label, folder in iter_scope_folders(ns, kind, True):
            for msg in subject_hits(folder, core):
                try:
                    subject = str(prop(msg, "Subject", ""))
                    if REPLY_ONLY_RE.match(subject):
                        continue
                    if strip_fwd_prefix(subject).casefold() != core.casefold():
                        continue
                    when_dt = mail_activity_time(msg, kind)
                    marker = user_property(msg, SOURCE_KEY_PROP)
                    exact_marker = bool(marker and marker == source_key)
                    after_source = bool(source_dt and when_dt and when_dt >= source_dt)
                    if not exact_marker and not after_source:
                        result["ignored_before_source"] += 1
                        continue
                    bucket.append({
                        "subject": subject,
                        "when": when_dt.strftime("%Y-%m-%d %H:%M:%S") if when_dt else "",
                        "to": str(prop(msg, "To", ""))[:160],
                        "exact_source_marker": exact_marker,
                    })
                except Exception:
                    continue
    if result["sent"]:
        result["status"] = "sent"
    elif result["drafts"]:
        result["status"] = "draft"
    return result


def run_relay_for_patrol(args, candidate: dict, mode: str) -> dict:
    """用同一套 relay 逻辑生成预览或草稿，并捕获结构化结果。"""
    relay_args = argparse.Namespace(
        category="search-optimization",
        mode=mode,
        ref=None,
        entry_id=candidate["entry_id"],
        store_id=candidate["store_id"],
        sender_email=getattr(args, "sender_email", ""),
        save_applicant=bool(getattr(args, "save_applicant", False)),
        use_heuristic=bool(getattr(args, "use_heuristic", False)),
        body_file="",
        body_format=getattr(args, "body_format", "auto"),
        no_greeting=bool(getattr(args, "no_greeting", False)),
        greeting=getattr(args, "greeting", ""),
        no_signature=bool(getattr(args, "no_signature", False)),
        no_attachments=bool(getattr(args, "no_attachments", False)),
        keep_inline=bool(getattr(args, "keep_inline", False)),
        confirm=False,
    )
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = cmd_relay(relay_args)
    raw = buf.getvalue().strip()
    if rc != 0:
        return {"ok": False, "error": f"relay 返回码 {rc}"}
    try:
        report = json.loads(raw)
    except Exception as exc:
        return {"ok": False, "error": f"无法解析 relay 输出: {exc}", "raw": raw[:1000]}
    report["body_text"] = _plain(report.get("body", ""))
    return {"ok": True, "report": report}


def cmd_patrol(args) -> int:
    ns = get_ns(get_outlook())
    candidates = find_latest_daily_search_candidate(ns, args.lookback_days)
    checked_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if not candidates:
        print(json.dumps({
            "command": "daily-search-opt-patrol",
            "status": "no_candidate",
            "checked_at": checked_at,
            "lookback_days": args.lookback_days,
            "result": f"近 {args.lookback_days} 天未发现日常搜索优化申请，未生成任何邮件。",
        }, ensure_ascii=False, indent=2))
        return 0

    candidate = candidates[0]
    source = candidate.pop("message")
    applicant = resolve_applicant(ns, source, use_heuristic=False)
    processed = find_source_outgoing(ns, source)
    base = {
        "command": "daily-search-opt-patrol",
        "checked_at": checked_at,
        "lookback_days": args.lookback_days,
        "candidate": candidate,
        "applicant": applicant,
        "processing": processed,
    }

    if processed["status"] == "sent":
        base.update(status="already_sent", action="none",
                    result="这封最新申请在收件后已有对应已发送邮件，未新建草稿。")
        print(json.dumps(base, ensure_ascii=False, indent=2))
        return 0
    if processed["status"] == "draft":
        base.update(status="draft_pending", action="none",
                    result="这封最新申请已有对应草稿，未重复新建，请直接检查现有草稿。")
        print(json.dumps(base, ensure_ascii=False, indent=2))
        return 0
    if args.mode == "status":
        base.update(status="unprocessed", action="none",
                    result="发现一封未处理的日常搜索优化申请；status 模式未生成邮件。")
        print(json.dumps(base, ensure_ascii=False, indent=2))
        return 0

    if args.mode == "draft":
        # 草稿前先做一次只读预检。申请人/收件人/正文有告警时不落半成品草稿。
        preflight = run_relay_for_patrol(args, candidate, "preview")
        if not preflight.get("ok"):
            base.update(status="error", action="failed", result=preflight.get("error", "草稿预检失败"))
            print(json.dumps(base, ensure_ascii=False, indent=2))
            return 1
        pre_report = preflight["report"]
        pre_warnings = list(pre_report.get("warnings", []))
        base["preflight"] = {
            "warnings": pre_warnings,
            "recipient_resolution": pre_report.get("recipient_resolution", []),
            "attachments": pre_report.get("attachments", []),
            "skipped_attachments": pre_report.get("skipped_attachments", []),
            "attachment_notes": pre_report.get("attachment_notes", []),
            "generated_attachment": pre_report.get("generated_attachment", {}),
        }
        if pre_warnings:
            base.update(
                needs_attention=True,
                status="needs_attention",
                action="none",
                result="草稿预检存在告警，未保存草稿：" + "；".join(pre_warnings),
            )
            print(json.dumps(base, ensure_ascii=False, indent=2))
            return 0
        relay = run_relay_for_patrol(args, candidate, "draft")
    else:
        relay = run_relay_for_patrol(args, candidate, args.mode)
    base["relay"] = relay
    if not relay.get("ok"):
        base.update(status="error", action="failed", result=relay.get("error", "生成失败"))
        print(json.dumps(base, ensure_ascii=False, indent=2))
        return 1
    report = relay["report"]
    warnings = report.get("warnings", [])
    base["needs_attention"] = bool(warnings)
    if args.mode == "preview":
        base.update(status="preview_ready", action="previewed",
                    result="已生成预览，未创建邮件。")
    else:
        if warnings:
            base.update(
                needs_attention=True,
                status="needs_attention",
                action="none",
                result="草稿创建阶段出现告警，请立即检查草稿：" + "；".join(warnings),
            )
        else:
            base.update(status="draft_created", action="draft_created",
                        result="已保存到 Outlook 草稿箱，未发送；请人工检查后自行发送。")
    print(json.dumps(base, ensure_ascii=False, indent=2))
    return 0


def cmd_list(args) -> int:
    for k, v in CATEGORIES.items():
        print(f"{k:<22} {v['label']:<18} {'已配置' if v['configured'] else '未配置':<6} "
              f"收件人={len(v['to'])} 默认抄送={len(v['cc'])}")
    print(f"\n申请人地址表: {APPLICANTS_FILE}")
    for n, e in sorted(load_applicants().items()):
        print(f"  {n:<24} {e}")
    return 0


def main() -> int:
    p = argparse.ArgumentParser(description="Outlook 申请邮件中转助手")
    sub = p.add_subparsers(dest="cmd", required=True)

    f = sub.add_parser("find", help="按关键词搜索邮箱")
    f.add_argument("--keyword", "-k", required=True)
    f.add_argument("--scope", choices=["inbox", "sent", "drafts", "all"], default="inbox")
    f.add_argument("--sender", default="")
    f.add_argument("--limit", type=int, default=0)
    f.add_argument("--compact", action="store_true")
    f.add_argument("--deep", action="store_true", help="连收件箱/已发送/草稿的子文件夹一起递归搜索（如 收件箱/Contact-15）")
    f.add_argument("--no-status", action="store_true", help="跳过已处理/未处理状态判定（更快）")
    f.add_argument("--status-max", type=int, default=8, help="最多对前 N 条做状态判定（默认 8，0 表示全部）")
    f.set_defaults(func=cmd_find)

    for name, fn in (("show", cmd_show), ("who", cmd_who)):
        s = sub.add_parser(name)
        s.add_argument("--ref", type=int)
        s.add_argument("--entry-id", default="")
        s.add_argument("--store-id", default="")
        s.add_argument("--use-heuristic", action="store_true",
                       help="允许用正文启发式猜测申请人地址（默认关闭，仅作线索展示）")
        s.set_defaults(func=fn)

    r = sub.add_parser("relay", help="生成中转申请邮件")
    r.add_argument("--category", "-c", required=True)
    r.add_argument("--ref", type=int)
    r.add_argument("--entry-id", default="")
    r.add_argument("--store-id", default="")
    r.add_argument("--mode", choices=["preview", "draft", "send"], default="preview")
    r.add_argument("--greeting", default="", help="把原正文称呼改写成「{称呼}好：」；不传则用类别默认称呼")
    r.add_argument("--no-greeting", action="store_true", help="不改写称呼，保留原正文称呼")
    r.add_argument("--use-heuristic", action="store_true",
                   help="允许用正文启发式猜测申请人地址（默认关闭，解析不出时会要求手动指定）")
    r.add_argument("--body-file", default="", help="整段正文覆盖")
    r.add_argument("--body-format", choices=["auto", "text", "html"], default="auto",
                   help="auto=原邮件有表格就保留 HTML；text=纯文本；html=强制 HTML")
    r.add_argument("--sender-email", default="", help="手动指定申请人邮箱")
    r.add_argument("--save-applicant", action="store_true", help="把解析到的申请人邮箱写入 applicants.json")
    r.add_argument("--no-attachments", action="store_true")
    r.add_argument("--keep-inline", action="store_true", help="保留判定为内嵌图片的附件")
    r.add_argument("--confirm", action="store_true")
    r.add_argument("--no-signature", action="store_true", help="不追加自己的签名（默认追加 Outook 签名库里的个人签名）")
    r.add_argument("--push-game", default="", help="PUSH：覆盖游戏名")
    r.add_argument("--push-date", default="", help="PUSH：覆盖推送日期")
    r.add_argument("--push-package", default="", help="PUSH：覆盖游戏包名")
    r.add_argument("--push-title", default="", help="PUSH：覆盖推送标题")
    r.add_argument("--push-description", default="", help="PUSH：覆盖推送描述")
    r.add_argument("--push-jump-target", default="", help="PUSH：覆盖跳转目标")
    r.add_argument("--push-audience-size", default="", help="PUSH：覆盖数据组量级")
    r.add_argument("--push-link", default="", help="PUSH：覆盖跳转链接")
    r.add_argument("--push-audience-id", default="", help="PUSH：覆盖人群包 ID")
    r.add_argument("--push-intro", default="", help="PUSH：覆盖表格前的申请说明")
    r.set_defaults(func=cmd_relay)

    patrol = sub.add_parser("patrol", help="日常搜索优化巡查（最新一封，检查去重后生成预览/草稿）")
    patrol.add_argument("--mode", choices=["status", "preview", "draft"], default="status")
    patrol.add_argument("--lookback-days", type=int, default=30,
                        help="只检查最近 N 天收到的申请（默认 30 天）")
    patrol.add_argument("--greeting", default="", help="覆盖默认称呼")
    patrol.add_argument("--no-greeting", action="store_true")
    patrol.add_argument("--body-format", choices=["auto", "text", "html"], default="auto")
    patrol.add_argument("--sender-email", default="", help="手动指定申请人邮箱")
    patrol.add_argument("--save-applicant", action="store_true")
    patrol.add_argument("--use-heuristic", action="store_true",
                        help="允许用正文启发式猜测申请人地址（默认关闭）")
    patrol.add_argument("--no-attachments", action="store_true")
    patrol.add_argument("--keep-inline", action="store_true")
    patrol.add_argument("--no-signature", action="store_true")
    patrol.set_defaults(func=cmd_patrol)

    sub.add_parser("list", help="列出申请类别").set_defaults(func=cmd_list)

    args = p.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
