#!/usr/bin/env python3
"""从搜索优化申请正文表格生成标准 .xls 附件。"""
from __future__ import annotations

import re
import tempfile
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

ATTACHMENT_NAME = "搜索词和联想词导入模板-移动端.xls"
HEADERS = ["词", "设备类型", "应用类型", "应用包名", "应用名称", "内容顺序", "开始时间", "结束时间"]
HEADER_KEY = ["词", "设备类型", "应用类型", "应用包名", "应用名称", "内容顺序", "开始时间", "结束时间"]


def _norm(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("\xa0", " ")).strip()


class _TableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.depth = 0
        self.rows: list[list[str]] = []
        self.tables: list[list[list[str]]] = []
        self.current_row: list[str] | None = None
        self.current_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs) -> None:
        tag = tag.lower()
        if tag == "table":
            if self.depth == 0:
                self.rows = []
            self.depth += 1
        elif tag == "tr" and self.depth == 1:
            self.current_row = []
        elif tag in {"td", "th"} and self.depth >= 1:
            self.current_cell = []

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in {"td", "th"} and self.current_cell is not None:
            if self.current_row is not None:
                self.current_row.append(_norm("".join(self.current_cell)))
            self.current_cell = None
        elif tag == "tr" and self.depth == 1 and self.current_row is not None:
            self.rows.append(self.current_row)
            self.current_row = None
        elif tag == "table" and self.depth:
            self.depth -= 1
            if self.depth == 0:
                self.tables.append(self.rows)
                self.rows = []

    def handle_data(self, data: str) -> None:
        if self.current_cell is not None:
            self.current_cell.append(data)


def extract_html_tables(body: str) -> list[list[list[str]]]:
    parser = _TableParser()
    parser.feed(str(body or ""))
    parser.close()
    return parser.tables


def _parse_date(value: Any) -> datetime | str:
    raw = _norm(value)
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y.%m.%d", "%Y年%m月%d日", "%Y/%m/%d %H:%M:%S"):
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            pass
    match = re.fullmatch(r"(\d{4})/(\d{1,2})/(\d{1,2})", raw)
    if match:
        try:
            return datetime(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            pass
    return raw


def _parse_int(value: Any) -> int | str:
    raw = _norm(value)
    try:
        return int(float(raw))
    except ValueError:
        return raw


def parse_search_opt_rows_from_html(body: str) -> tuple[list[dict], list[str], list[str]]:
    rows: list[dict] = []
    warnings: list[str] = []
    notes: list[str] = []

    selected: list[list[str]] | None = None
    for table in extract_html_tables(body):
        if not table:
            continue
        header = [_norm(v) for v in table[0][:8]]
        if header == HEADER_KEY:
            selected = table
            break

    if selected is None:
        return [], ["正文里未找到‘词 / 设备类型 / 应用类型 / 应用包名 / 应用名称 / 内容顺序 / 开始时间 / 结束时间’表格，无法生成附件。"], []

    for index, raw_row in enumerate(selected[1:], start=2):
        values = [*raw_row[:8], *([""] * max(0, 8 - len(raw_row)))]
        values = values[:8]
        if not any(_norm(v) for v in values):
            continue
        keyword, device_raw, app_raw, package, app_name, order_raw, start_raw, end_raw = [_norm(v) for v in values]
        missing = []
        if not keyword:
            missing.append("词")
        if not package:
            missing.append("应用包名")
        if not app_name:
            missing.append("应用名称")
        if not start_raw:
            missing.append("开始时间")
        if not end_raw:
            missing.append("结束时间")
        if missing:
            warnings.append(f"申请表第 {index} 行缺少：{'、'.join(missing)}。")
            continue

        start = _parse_date(start_raw)
        end = _parse_date(end_raw)
        if not isinstance(start, datetime):
            warnings.append(f"申请表第 {index} 行开始时间无法识别：{start_raw}。")
        if not isinstance(end, datetime):
            warnings.append(f"申请表第 {index} 行结束时间无法识别：{end_raw}。")
        if isinstance(start, datetime) and isinstance(end, datetime) and end < start:
            notes.append(f"申请表第 {index} 行结束时间 {end_raw} 早于开始时间 {start_raw}，已按原邮件保留，请核对。")

        rows.append({
            "keyword": keyword,
            "device_type": _parse_int(device_raw),
            "app_type": _parse_int(app_raw),
            "package": package,
            "app_name": app_name,
            "content_order": _parse_int(order_raw),
            "start": start,
            "end": end,
            "start_raw": start_raw,
            "end_raw": end_raw,
        })

    if not rows:
        warnings.append("申请正文表格没有可写入附件的需求行。")
    return rows, warnings, notes


def write_search_opt_xls(rows: list[dict], target: Path) -> None:
    try:
        import xlwt  # type: ignore
    except ImportError as exc:
        raise RuntimeError("缺少 xlwt，请先执行：python -m pip install xlwt") from exc

    target.parent.mkdir(parents=True, exist_ok=True)
    book = xlwt.Workbook(encoding="utf-8")
    sheet = book.add_sheet("导入模板")

    header_style = xlwt.easyxf(
        "font: bold on, color white; pattern: pattern solid, fore_colour gray25; "
        "align: horiz center, vert center; borders: left thin, right thin, top thin, bottom thin"
    )
    body_style = xlwt.easyxf("align: vert center; borders: left thin, right thin, top thin, bottom thin")
    center_style = xlwt.easyxf("align: horiz center, vert center; borders: left thin, right thin, top thin, bottom thin")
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
            item["app_name"], item["content_order"], item["start"], item["end"],
        ]
        for col, value in enumerate(values):
            if isinstance(value, datetime):
                sheet.write(row_index, col, value, date_style)
            elif col in (1, 2, 5) and isinstance(value, int):
                sheet.write(row_index, col, value, center_style)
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


def build_search_opt_attachment(body: str, target_dir: Path | None = None) -> dict:
    rows, warnings, notes = parse_search_opt_rows_from_html(body)
    if not rows:
        return {"ok": False, "warnings": warnings, "notes": notes, "rows": []}

    output_dir = target_dir or (Path(tempfile.gettempdir()) / "outlook_app_mail_daily" / datetime.now().strftime("%Y%m%d_%H%M%S"))
    output_dir.mkdir(parents=True, exist_ok=True)
    target = output_dir / ATTACHMENT_NAME
    write_search_opt_xls(rows, target)
    return {
        "ok": True,
        "path": str(target),
        "name": ATTACHMENT_NAME,
        "bytes": target.stat().st_size,
        "rows": rows,
        "row_count": len(rows),
        "warnings": warnings,
        "notes": notes,
        "columns": HEADERS,
        "sheets": ["导入模板", "导入字段类型说明", "Sheet3"],
    }
