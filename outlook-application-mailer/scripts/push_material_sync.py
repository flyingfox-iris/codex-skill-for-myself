#!/usr/bin/env python3
"""PUSH申请+物料同步：字段解析、正文重建与物料提取。"""
from __future__ import annotations

import html
import re
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Iterable


PLACEHOLDER = "【待补充】"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}


class _TextExtractor(HTMLParser):
    """把 Outlook HTML 转成便于字段解析的逐行文本。"""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.skip_depth = 0

    def handle_starttag(self, tag: str, attrs) -> None:
        tag = tag.lower()
        if tag in {"head", "script", "style"}:
            self.skip_depth += 1
            return
        if self.skip_depth:
            return
        if tag in {"br", "div", "p", "tr", "li", "table", "h1", "h2", "h3", "h4", "h5", "h6"}:
            self.parts.append("\n")
        elif tag in {"td", "th"}:
            self.parts.append(" | ")

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in {"head", "script", "style"}:
            self.skip_depth = max(0, self.skip_depth - 1)
            return
        if self.skip_depth:
            return
        if tag in {"div", "p", "tr", "li", "table", "h1", "h2", "h3", "h4", "h5", "h6"}:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if not self.skip_depth:
            self.parts.append(data)

    def text(self) -> str:
        raw = "".join(self.parts).replace("\xa0", " ")
        lines = []
        for line in raw.splitlines():
            line = re.sub(r"\s+", " ", line).strip()
            line = re.sub(r"^(?:\|\s*)+|(?:\s*\|)+$", "", line).strip()
            if line and line != "|":
                lines.append(line)
        return "\n".join(lines)


def html_to_lines(value: str) -> list[str]:
    if not value:
        return []
    parser = _TextExtractor()
    try:
        parser.feed(value)
        parser.close()
        text = parser.text()
    except Exception:
        text = re.sub(r"(?is)<(script|style|head).*?</\1>", " ", value)
        text = re.sub(r"(?i)<br\s*/?>|</(?:div|p|tr|li)>", "\n", text)
        text = re.sub(r"(?s)<[^>]+>", " ", text)
        text = html.unescape(text).replace("\xa0", " ")
        text = re.sub(r"[ \t]+", " ", text)
    return [x.strip() for x in text.splitlines() if x.strip()]


def _trim_source_lines(lines: list[str]) -> list[str]:
    """只保留申请正文，去掉原申请人签名和历史转发。"""
    out: list[str] = []
    stop_markers = (
        "发件人:", "发件人：", "发送时间:", "发送时间：", "From:", "Best Regards",
        "本电邮及其附件为保密信息", "Confidential",
    )
    for idx, line in enumerate(lines):
        if any(line.startswith(marker) for marker in stop_markers):
            break
        # 「Contact-11 Contact-11 游戏运营」这类签名抬头，通常紧跟在申请字段后。
        if idx > 0 and re.search(r"(?:游戏运营|产品运营|运营经理)$", line):
            break
        out.append(line)
    return out


def _first_match(patterns: Iterable[str], text: str, flags: int = re.I) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, flags)
        if match:
            value = match.group(1) if match.lastindex else match.group(0)
            value = re.sub(r"\s+", " ", value).strip(" ：:，,；;")
            if value:
                return value
    return ""


def _extract_game_from_subject(subject: str) -> str:
    subject = str(subject or "").strip()
    bracket = re.search(r"《([^》]{1,60})》", subject)
    if bracket:
        return bracket.group(1).strip()
    cleaned = re.sub(r"^\s*(?:转发|回复|答复|RE|FW|FWD)\s*[:：]\s*", "", subject, flags=re.I)
    cleaned = re.split(
        r"(?:首发)?物料\s*[+＋&和及]?\s*(?:推送|PUSH)|(?:PUSH|推送)(?:申请)?\s*[+＋&和及]?\s*物料|"
        r"(?:PUSH|推送)(?:申请)?",
        cleaned,
        maxsplit=1,
        flags=re.I,
    )[0]
    cleaned = re.sub(r"(?:申请|首发|上线)$", "", cleaned).strip(" -_：:，,+＋&")
    return cleaned if len(cleaned) <= 60 else ""


def _extract_date(text: str) -> str:
    return _first_match([
        r"(?:推送日期|PUSH日期|Push日期)\s*[：:]\s*([^\n，,；;。]+)",
        r"((?:\d{1,2}月\d{1,2}日|\d{4}[/-]\d{1,2}[/-]\d{1,2})"
        r"(?:\s*\d{1,2}\s*[：:]\s*\d{2})?\s*(?:至|到|—|–|-)\s*"
        r"(?:\d{1,2}月\d{1,2}日|\d{4}[/-]\d{1,2}[/-]\d{1,2})"
        r"(?:\s*\d{1,2}\s*[：:]\s*\d{2})?)",
    ], text)


def _extract_jump_link(text: str) -> str:
    direct = re.search(r"(leapp://[^\s<>\"']+)", text, re.I)
    if direct:
        return html.unescape(direct.group(1)).rstrip("，,。；;")
    return _first_match([
        r"(?:附)?跳转链接\s*[：:]\s*(https?://[^\s<>\"']+)",
        r"(?:跳转链接|落地页|链接)\s*[：:]\s*(https?://[^\s<>\"']+)",
    ], text)


def _extract_audience_id(text: str) -> str:
    return _first_match([
        r"(?:人群包\s*ID|人群包|包ID)\s*[：:]\s*([0-9]{8,})",
        r"\bID\s*[：:]\s*([0-9]{8,})",
    ], text)


def _extract_audience_size(text: str) -> str:
    return _first_match([
        r"(?:数据组量级|量级)\s*[：:]\s*([^\n，,；;。]+)",
        r"((?:仅|安卓|iOS|iOS端|Pad端|Phone端)[^\n，,；;。]{0,30}"
        r"(?:端)?\s*[：:]\s*[\d,，.]+\s*(?:万|w|W|人)?)",
    ], text)


def parse_push_fields(
    html_body: str,
    text_body: str,
    subject: str,
    sender_name: str = "",
    overrides: dict[str, str] | None = None,
) -> dict[str, Any]:
    """从原申请中解析 PUSH 字段。解析不到时保留占位符，不猜业务值。"""
    overrides = {k: str(v).strip() for k, v in (overrides or {}).items() if str(v or "").strip()}
    lines = _trim_source_lines(html_to_lines(html_body) or html_to_lines(text_body))
    text = "\n".join(lines)
    warnings: list[str] = []
    notes: list[str] = []

    game = overrides.get("game") or _first_match([
        r"游戏名称\s*[：:]\s*([^\n，,；;。]+)",
        r"游戏\s*[：:]\s*《?([^》\n，,；;。]+)》?",
    ], text) or _extract_game_from_subject(subject)
    package = overrides.get("package") or _first_match([
        r"(?:游戏包名|包名|应用包名)\s*[：:]\s*([^\s，,；;。]+)",
        r"\b(com\.[A-Za-z0-9._]+)\b",
    ], text)
    push_date = overrides.get("push_date") or _extract_date(text)
    push_title = overrides.get("title") or _first_match([
        r"标题\s*[：:]\s*([^\n]+)",
        r"推送标题\s*[：:]\s*([^\n]+)",
    ], text)
    description = overrides.get("description") or _first_match([
        r"描述\s*[：:]\s*([^\n]+)",
        r"推送描述\s*[：:]\s*([^\n]+)",
    ], text)
    jump_target = overrides.get("jump_target") or _first_match([
        r"跳转目标\s*[：:]\s*([^\n，,；;。]+)",
        r"跳转(?:页面)?\s*[：:]\s*(游戏详情页)",
    ], text)
    if not jump_target:
        jump_target = "游戏详情页"
        notes.append("原文未单独写跳转目标，已按已发送模板默认为“游戏详情页”。")
    jump_link = overrides.get("jump_link") or _extract_jump_link(text)
    audience_size = overrides.get("audience_size") or _extract_audience_size(text)
    audience_id = overrides.get("audience_id") or _extract_audience_id(text)
    intro = overrides.get("intro") or (
        f"现需申请《{game}》Push资源，推送日期{push_date}，物料如下辛苦Contact-01审核"
        if game and push_date else ""
    )

    required = [
        ("game", game, "游戏名"),
        ("push_date", push_date, "推送日期"),
        ("package", package, "游戏包名"),
        ("title", push_title, "推送标题"),
        ("description", description, "推送描述"),
    ]
    for field, value, label in required:
        if not value:
            warnings.append(f"未解析到{label}，正文已保留“{PLACEHOLDER}”，请补全后再发送。")
    supplementary = [
        (audience_size, "数据组量级"),
        (jump_link, "跳转链接"),
        (audience_id, "人群包ID"),
    ]
    for value, label in supplementary:
        if not value:
            warnings.append(f"未解析到{label}，正文已保留“{PLACEHOLDER}”，请补全后再发送。")

    return {
        "game": game or PLACEHOLDER,
        "push_date": push_date or PLACEHOLDER,
        "package": package or PLACEHOLDER,
        "title": push_title or PLACEHOLDER,
        "description": description or PLACEHOLDER,
        "jump_target": jump_target or "游戏详情页",
        "audience_size": audience_size or PLACEHOLDER,
        "jump_link": jump_link or PLACEHOLDER,
        "audience_id": audience_id or PLACEHOLDER,
        "intro": intro or PLACEHOLDER,
        "subject": f"《{game}》PUSH申请+物料同步" if game else f"《{PLACEHOLDER}》PUSH申请+物料同步",
        "sender_name": sender_name,
        "warnings": warnings,
        "notes": notes,
        "source_text_excerpt": text[:3500],
    }


def build_push_html(fields: dict[str, Any], greeting_name: str = "Contact-01", greeting_suffix: str = "，") -> str:
    """按已发送成品重建正文，不带原申请人签名和历史转发链。"""
    esc = lambda value: html.escape(str(value or ""), quote=True)
    game = fields.get("game") or PLACEHOLDER
    push_date = fields.get("push_date") or PLACEHOLDER
    package = fields.get("package") or PLACEHOLDER
    title = fields.get("title") or PLACEHOLDER
    description = fields.get("description") or PLACEHOLDER
    jump_target = fields.get("jump_target") or "游戏详情页"
    audience_size = fields.get("audience_size") or PLACEHOLDER
    jump_link = fields.get("jump_link") or PLACEHOLDER
    audience_id = fields.get("audience_id") or PLACEHOLDER
    greeting = f"{greeting_name}好{greeting_suffix}"
    intro = fields.get("intro") or (
        f"现需申请《{game}》Push资源，推送日期{push_date}，物料如下辛苦Contact-01审核"
    )

    cell = (
        "direction:ltr;text-align:center;white-space:nowrap;border-width:0.5pt;"
        "border-style:solid;border-color:#000;padding:2px 5px;vertical-align:middle;"
        "font-family:Aptos,Arial,sans-serif;font-size:11pt;color:#000"
    )
    head = cell + ";background-color:#ffff00;font-weight:bold"
    body_style = (
        "direction:ltr;font-family:Aptos,Arial,sans-serif;font-size:12pt;color:#000"
    )
    return f'''<html>
<head><style type="text/css">p {{margin:0 0 0 0;}}</style></head>
<body dir="ltr">
<div style="{body_style}">{esc(greeting)}</div>
<div style="{body_style}"><br></div>
<div style="{body_style}">{esc(intro)}</div>
<div style="{body_style}"><br></div>
<table cellspacing="0" cellpadding="0" border="0" style="direction:ltr;width:960pt;border-collapse:collapse;border-spacing:0;table-layout:fixed">
<tbody>
<tr>
<td style="{head};width:105pt">推送日期</td>
<td style="{head};width:70pt">游戏</td>
<td style="{head};width:185pt">游戏包名</td>
<td style="{head};width:230pt">文案</td>
<td style="{head};width:110pt">跳转目标</td>
<td style="{head};width:150pt">数据组量级</td>
</tr>
<tr>
<td style="{cell};white-space:normal">{esc(push_date)}</td>
<td style="{cell};white-space:normal">《{esc(game)}》</td>
<td style="{cell};white-space:normal">{esc(package)}</td>
<td style="{cell};white-space:normal">标题：{esc(title)}<br>描述：{esc(description)}</td>
<td style="{cell};white-space:normal">{esc(jump_target)}</td>
<td style="{cell};white-space:normal">{esc(audience_size)}</td>
</tr>
</tbody>
</table>
<div style="{body_style}"><br></div>
<div style="{body_style}"><b>附跳转链接：{esc(jump_link)}</b></div>
<div style="{body_style}"><b>人群包ID：{esc(audience_id)}</b></div>
<div style="{body_style}"><br></div>
</body>
</html>'''


def _zip_member_name(info: zipfile.ZipInfo) -> str:
    name = info.filename
    if not (info.flag_bits & 0x800):
        try:
            name = name.encode("cp437").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return name.replace("\\", "/")


def _material_kind(name: str) -> str:
    base = Path(name).name.strip()
    lower = base.lower()
    if not base or base.startswith("._") or "/__MACOSX/" in f"/{name}/":
        return ""
    if Path(base).suffix.lower() not in IMAGE_EXTS:
        return ""
    compact = lower.replace(" ", "")
    if "push" in compact and "icon" in compact:
        return "icon"
    if "push" in compact and ("弹窗大图" in base or re.search(r"\d+_\d+", base)):
        return "popup"
    return ""


def extract_push_materials(files: list[dict[str, str]], outdir: Path) -> dict[str, Any]:
    """从原邮件 ZIP 中提取 PUSH 首页弹窗大图和 icon。"""
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    found: dict[str, dict[str, Any]] = {}
    zips: list[str] = []
    warnings: list[str] = []
    skipped: list[str] = []

    for item in files:
        path = Path(str(item.get("path") or ""))
        display_name = str(item.get("name") or path.name)
        if not path.is_file() or not zipfile.is_zipfile(path):
            continue
        zips.append(display_name)
        try:
            with zipfile.ZipFile(path) as zf:
                candidates: list[tuple[zipfile.ZipInfo, str, str]] = []
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    decoded = _zip_member_name(info)
                    kind = _material_kind(decoded)
                    if kind:
                        candidates.append((info, decoded, kind))
                for info, decoded, kind in sorted(candidates, key=lambda x: x[0].file_size, reverse=True):
                    # 同一类别保留体积最大的正常文件，排除 AppleDouble 元数据。
                    if kind in found:
                        skipped.append(f"{display_name}/{decoded}（同类物料已有更大文件）")
                        continue
                    dest = outdir / Path(decoded).name
                    if dest.exists():
                        dest = outdir / f"{kind}_{dest.name}"
                    with zf.open(info) as src, dest.open("wb") as dst:
                        dst.write(src.read())
                    found[kind] = {
                        "name": Path(decoded).name,
                        "path": str(dest),
                        "bytes": int(dest.stat().st_size),
                        "from_zip": display_name,
                        "kind": kind,
                    }
        except Exception as exc:
            warnings.append(f"读取物料压缩包 {display_name} 失败：{exc}")

    attachments = [found[k] for k in ("popup", "icon") if k in found]
    if not zips:
        warnings.append("未找到包含 PUSH 物料的 ZIP 附件；未回带原申请人签名图或历史图片。")
    elif not found:
        warnings.append("ZIP 中未识别出 PUSH 首页弹窗大图或 push icon，请人工检查原附件。")
    elif len(found) == 1:
        missing = "push icon" if "icon" not in found else "PUSH 首页弹窗大图"
        warnings.append(f"ZIP 中只识别出一个正式物料，缺少{missing}，请人工检查。")
    return {
        "attachments": attachments,
        "zips": zips,
        "warnings": warnings,
        "skipped": skipped,
    }