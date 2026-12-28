"""Declarative HTML and CSV view. Raw audit outputs remain independent."""
from __future__ import annotations

import csv
import re
from html import escape
from itertools import groupby
from pathlib import Path


def validate_report(spec, fields):
    allowed = {"title", "columns", "filter", "group_by", "sort_by", "accent", "note", "labels"}
    if not isinstance(spec, dict) or set(spec) - allowed:
        raise ValueError("report 配置有未知选项")
    keys = set(fields)
    columns = spec.get("columns")
    if not isinstance(columns, dict) or not columns or not columns.keys() <= keys:
        raise ValueError("report.columns 应为已知字段到标题的映射")
    for value in [spec.get("title", "巡检报告"), *columns.values()]:
        if not isinstance(value, str) or not value.strip():
            raise ValueError("报告名称和列名应为非空文本")
    if len({v.strip().casefold() for v in columns.values()}) != len(columns):
        raise ValueError("report.columns 标题重复")
    if not isinstance(spec.get("note", ""), str):
        raise ValueError("report.note 应为文本")
    color = spec.get("accent", "#087c76")
    if not isinstance(color, str) or not re.fullmatch("#[0-9a-fA-F]{6}", color):
        raise ValueError("report.accent 示例 #087c76")
    if "group_by" in spec and (not isinstance(spec["group_by"], str) or spec["group_by"] not in keys):
        raise ValueError("report.group_by 应为已知字段")
    order = spec.get("sort_by", [])
    if not isinstance(order, list) or any(not isinstance(k, str) or k not in keys for k in order):
        raise ValueError("report.sort_by 应为字段列表")
    for name in ("filter", "labels"):
        mapping = spec.get(name, {})
        if not isinstance(mapping, dict) or not mapping.keys() <= keys:
            raise ValueError(f"report.{name} 需要已知字段")
        for values in mapping.values():
            if name == "filter":
                if not isinstance(values, list) or not values or not all(isinstance(v, str) for v in values):
                    raise ValueError("report.filter 需要非空文本数组")
            elif not isinstance(values, dict) or not all(isinstance(v, str) for v in values.values()):
                raise ValueError("report.labels 需要文本映射")
    return spec


def _cell(value):
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", value)
    return "'" + text if text.replace("\ufeff", "").lstrip().startswith(("=", "+", "-", "@")) else text


def write_report(output: Path, spec, rows):
    output = Path(output)
    output.mkdir(exist_ok=True, parents=True)
    columns, groups = spec["columns"], spec.get("group_by")
    filters, labels = spec.get("filter", {}), spec.get("labels", {})
    title = escape(spec.get("title", "巡检报告"))
    accent = spec.get("accent", "#087c76")

    def raw(row, field):
        value = row.get(field)
        return "" if value is None else str(value)

    def show(row, field):
        value = raw(row, field)
        return labels.get(field, {}).get(value, value)

    selected = [r for r in rows if all(raw(r, k) in values for k, values in filters.items())]
    order = ([groups] if groups else []) + spec.get("sort_by", [])
    if order:
        selected.sort(key=lambda row: tuple(raw(row, k) for k in order))
    with (output / "report.csv").open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow([_cell(label) for label in columns.values()])
        for row in selected:
            writer.writerow([_cell(show(row, k)) for k in columns])
    with (output / "report.html").open("w", encoding="utf-8") as stream:
        stream.write(f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<title>{title}</title><style>
body{{margin:0;background:#f4f7fa;color:#173148;font:15px/1.6 system-ui,'Microsoft YaHei',sans-serif}}
main{{margin:auto;max-width:1160px;padding:30px 4%}}header{{border-top:5px solid {accent};padding:16px 0}}
h1{{font-size:27px;margin:0 0 6px}}h2{{font-size:17px;margin:22px 0 8px}}
p{{color:#475e71;margin:6px 0}}section{{background:white;overflow:auto;border-radius:8px}}
table{{border-spacing:0;width:100%;text-align:left}}th,td{{padding:11px 14px;border-bottom:1px solid #dfe6ee}}
th{{background:#e6eef5;white-space:nowrap}}td{{white-space:pre-wrap;overflow-wrap:anywhere;min-width:5em}}
tr:hover td{{background:#f1f8fa}}@media print{{main{{padding:0}}section{{overflow:visible}}tr{{break-inside:avoid}}}}
</style></head><body><main><header><h1>{title}</h1>
<p>共 {len(selected)} 条记录</p><p>{escape(spec.get("note", ""))}</p></header>""")
        headers = "".join(f"<th>{escape(v)}</th>" for v in columns.values())
        for value, members in groupby(selected, key=lambda r: raw(r, groups) if groups else ""):
            if groups:
                text = labels.get(groups, {}).get(value, value) or "未填写"
                stream.write(f"<h2>{escape(columns.get(groups, groups))} · {escape(text)}</h2>")
            stream.write(f"<section><table><thead><tr>{headers}</tr></thead><tbody>")
            for row in members:
                stream.write("<tr>" + "".join(f"<td>{escape(show(row, k))}</td>" for k in columns) + "</tr>")
            stream.write("</tbody></table></section>")
        if not selected:
            stream.write("<p>没有符合筛选条件的记录。</p>")
        stream.write("</main></body></html>")

    # Use the same selection for the spreadsheet. Split at Excel's row limit.
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    book = Workbook(write_only=True)
    for offset in range(0, max(1, len(selected)), 1048575):
        sheet = book.create_sheet("Report" if not offset else f"Report {offset // 1048575 + 1}")
        sheet.freeze_panes = "A2"
        header = []
        for column, label in enumerate(columns.values(), 1):
            sheet.column_dimensions[get_column_letter(column)].width = min(48, max(22, len(label) * 2 + 6))
            cell = WriteOnlyCell(sheet, value=_cell(label))
            cell.fill = PatternFill("solid", fgColor=accent[1:])
            cell.font = Font(bold=True, color="FFFFFF")
            header.append(cell)
        sheet.append(header)
        limit = min(len(selected), offset + 1048575)
        for i in range(offset, limit):
            row = selected[i]
            sheet.append([row[k] if type(row.get(k)) in (int, float) and k not in labels
                          else _cell(show(row, k)) for k in columns])
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{limit - offset + 1}"
    book.save(output / "report.xlsx")
