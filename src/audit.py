"""Read rows, normalize identifiers, reconcile against assets and write reports."""

from __future__ import annotations

import csv
import ipaddress
import json
import math
from decimal import Decimal, InvalidOperation, localcontext
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable
from itertools import islice
from zipfile import BadZipFile

from openpyxl.cell import WriteOnlyCell
from openpyxl.utils import get_column_letter

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


FIELDS = (
    "asset_id", "device_type", "vendor", "model", "status", "location",
    "management_ip", "business_ip", "bmc_ip", "serial_number", "project",
)
IDENTIFIERS = ("serial_number", "asset_id", "management_ip", "bmc_ip")
IP_FIELDS = {"management_ip", "business_ip", "bmc_ip"}
UPPER_FIELDS = {"asset_id", "serial_number", "model"}
NULLS = {"", "null", "none", "nan", "n/a", "na", "-"}
ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
REPORT_FIELDS = (
    "source", "source_row", "status", "matched_asset_row", "match_key",
    "asset_id", "serial_number", "management_ip", "bmc_ip",
    "field", "old_value", "new_value", "reason",
)


@dataclass
class Record:
    source: str
    source_row: int
    data: dict[str, str]
    invalid: list[str] = field(default_factory=list)
    duplicate: list[str] = field(default_factory=list)


def _cell(value: object) -> str:
    if value is None:
        return ""
    value = str(value).strip()
    return "" if value.casefold() in NULLS else value


def _normalize(field_name: str, value: object) -> tuple[str, bool]:
    value = _cell(value)
    if not value:
        return "", False
    if field_name in IP_FIELDS:
        try:
            return str(ipaddress.ip_address(value)), False
        except ValueError:
            return value, True
    if field_name in UPPER_FIELDS:
        return value.upper(), False
    if field_name in {"vendor", "device_type", "status"}:
        return value.casefold(), False
    return value, False


def _unique_keys(pairs):
    obj = {}
    for key, value in pairs:
        if key in obj:
            raise ValueError(f"配置存在重复键 {key}")
        obj[key] = value
    return obj


@dataclass(frozen=True)
class Policy:
    fields: tuple[str, ...] = FIELDS
    identifiers: tuple[str, ...] = IDENTIFIERS
    normalize: dict = field(default_factory=dict)
    rules: dict = field(default_factory=dict)
    report: dict | None = None


def _number(value):
    try:
        return type(value) in (int, float) and math.isfinite(value)
    except OverflowError:
        return False


def _decimal(value):
    number = Decimal(str(value))
    if not number.is_finite() or abs(number.adjusted()) > 300 or len(number.as_tuple().digits) > 300:
        raise InvalidOperation()
    return number


def _config(path: Path | None) -> tuple[dict, Policy]:
    if path is None:
        return {}, Policy()
    def invalid_constant(value):
        raise ValueError(f"配置包含无效数值 {value}")
    config = json.loads(Path(path).read_text(encoding="utf-8-sig"), object_pairs_hook=_unique_keys,
                        parse_constant=invalid_constant)
    if not isinstance(config, dict) or config.get("version") not in ("1", "2"):
        raise ValueError("配置 version 必须为字符串 1 或 2")
    allowed = {"version", "sources"}
    if config["version"] == "2":
        allowed |= {"fields", "identifiers", "normalize", "rules", "report"}
    if set(config) - allowed or not isinstance(config.get("sources"), dict) or set(config["sources"]) - {"assets", "bm", "collected"}:
        raise ValueError("配置 sources 或顶层字段无效")
    if config["version"] == "2" and not (set(config) - {"version", "sources"}):
        raise ValueError("配置 version 2 需要至少一个扩展设置")
    extra = config.get("fields", [])
    if (not isinstance(extra, list) or any(not isinstance(k, str) or not re.fullmatch(r"[a-z][a-z0-9_]{0,63}", k) for k in extra)
            or len(set(extra)) != len(extra) or set(extra) & (set(FIELDS) | set(REPORT_FIELDS))):
        raise ValueError("配置 fields 须为不重复的新增小写字段名")
    fields = FIELDS + tuple(extra)
    ids = config.get("identifiers", list(IDENTIFIERS))
    if (not isinstance(ids, list) or not ids or any(not isinstance(k, str) or k not in fields for k in ids)
            or len(set(ids)) != len(ids)):
        raise ValueError("配置 identifiers 无效")
    normal = config.get("normalize", {})
    if (not isinstance(normal, dict) or set(normal) - set(fields)
            or any(v not in ("default", "text", "upper", "lower", "casefold", "number", "ip", "strip") for v in normal.values())):
        raise ValueError("配置 normalize 无效")
    if any(normal.get(k) == "number" for k in ids):
        raise ValueError("配置关联字段不能使用 number 清洗")
    rules = config.get("rules", {})
    if not isinstance(rules, dict) or set(rules) - set(fields):
        raise ValueError("配置 rules 字段无效")
    for name, rule in rules.items():
        if not isinstance(rule, dict) or set(rule) - {"compare", "ignore_case", "tolerance", "allowed", "min", "max"}:
            raise ValueError(f"{name} 核对规则无效")
        if any(type(rule[k]) is not bool for k in ("compare", "ignore_case") if k in rule):
            raise ValueError(f"{name} 布尔规则无效")
        if any(not _number(rule[k]) for k in ("tolerance", "min", "max") if k in rule):
            raise ValueError(f"{name} 数值规则无效")
        if rule.get("tolerance", 0) < 0 or ("min" in rule and "max" in rule and rule["min"] > rule["max"]):
            raise ValueError(f"{name} 数值范围无效")
        if "allowed" in rule and (not isinstance(rule["allowed"], list) or not rule["allowed"]
                                  or any(not isinstance(v, (str, int, float)) or isinstance(v, bool) for v in rule["allowed"])):
            raise ValueError(f"{name} 允许值无效")
    report = config.get("report")
    if "report" in config:
        from .report_view import validate_report
        validate_report(report, tuple(REPORT_FIELDS) + tuple(k for k in fields if k not in REPORT_FIELDS))
    policy = Policy(fields, tuple(ids), normal, rules, report)
    for source, spec in config["sources"].items():
        if not isinstance(spec, dict) or set(spec) - {"sheet", "header_row", "columns", "required"}:
            raise ValueError(f"{source} 表配置有误")
        line = spec.get("header_row", 1)
        if type(line) is not int or not 1 <= line <= 1048576:
            raise ValueError(f"{source} 表头行号无效")
        if "sheet" in spec and (not isinstance(spec["sheet"], str) or not spec["sheet"].strip()):
            raise ValueError(f"{source} 工作表名无效")
        columns = spec.get("columns", {})
        if (not isinstance(columns, dict) or set(columns) - set(fields)
                or any(not isinstance(v, str) or not _cell(v) for v in columns.values())
                or len({_cell(v).casefold() for v in columns.values()}) != len(columns)):
            raise ValueError(f"{source} 列映射无效或重复")
        required = spec.get("required", [])
        if (not isinstance(required, list) or any(k not in fields for k in required)
                or len(set(required)) != len(required)):
            raise ValueError(f"{source} 必填字段无效")
    return config["sources"], policy


def _clean(name, value, policy):
    mode = policy.normalize.get(name, "default")
    if mode == "default":
        return _normalize(name, value)
    value = _cell(value)
    if not value:
        return "", False
    if mode == "ip":
        try:
            return str(ipaddress.ip_address(value)), False
        except ValueError:
            return value, True
    if mode == "number":
        try:
            number = _decimal(value)
            text = format(number, "f")
            if "." in text:
                text = text.rstrip("0").rstrip(".")
            return ("0" if number == 0 else text), False
        except (InvalidOperation, ValueError):
            return value, True
    return {"text": lambda v: v, "strip": lambda v: v, "upper": str.upper,
            "lower": str.lower, "casefold": str.casefold}[mode](value), False


def _rule_problem(value, rule):
    if not value:
        return ""
    fold = lambda v: str(v).casefold() if rule.get("ignore_case") else str(v)
    if "allowed" in rule and fold(value) not in {fold(v) for v in rule["allowed"]}:
        return "value_not_allowed"
    if "min" in rule or "max" in rule or "tolerance" in rule:
        try:
            n = _decimal(value)
        except (InvalidOperation, ValueError):
            return "invalid_number"
        if "min" in rule and n < _decimal(rule["min"]):
            return "below_minimum"
        if "max" in rule and n > _decimal(rule["max"]):
            return "above_maximum"
    return ""


def _equal(old, new, rule):
    if "tolerance" in rule:
        try:
            with localcontext() as context:
                context.prec = 650
                return abs(_decimal(old) - _decimal(new)) <= _decimal(rule["tolerance"])
        except (InvalidOperation, ValueError):
            return False
    if rule.get("ignore_case"):
        return old.casefold() == new.casefold()
    return old == new


def _parse_rows(rows, source: str, spec: dict, trace: dict, policy: Policy) -> list[Record]:
    line = spec.get("header_row", 1)
    rows = islice(rows, line - 1, None)
    header = next(rows, None)
    if not header:
        raise ValueError(f"{source} 缺少表头")
    labels = [_cell(v).casefold() for v in header]
    mapping = {_cell(label).casefold(): key for key, label in spec.get("columns", {}).items()}
    if mapping.keys() - set(labels):
        raise ValueError(f"{source} 未找到映射列 {sorted(mapping.keys() - set(labels))}")
    headers = [mapping.get(label, label) for label in labels]
    if not any(name in policy.fields for name in headers):
        raise ValueError(f"{source} 没有可识别字段；可用字段：{', '.join(policy.fields)}")
    if any(not name for name in headers) or len(set(headers)) != len(headers):
        raise ValueError(f"{source} 表头存在空列名或重复列名")
    if set(spec.get("required", [])) - set(headers):
        raise ValueError(f"{source} 缺少必填列")
    trace.update(header_row=line, columns={k: str(v) for k, v in zip(headers, header) if k in policy.fields},
                 required=spec.get("required", []))
    records = []
    for row_number, values in enumerate(rows, start=line + 1):
        if any(_cell(v) for v in values[len(headers):]):
            raise ValueError(f"{source} 第 {row_number} 行有表头之外的非空数据")
        raw = dict(zip(headers, values))
        record = Record(source, row_number, {})
        for name in policy.fields:
            value, bad = _clean(name, raw.get(name), policy)
            record.data[name] = value
            if bad:
                record.invalid.append(name)
        records.append(record)
    return records


def _read_rows(path: Path, source: str, spec: dict, trace: dict, policy: Policy) -> list[Record]:
    trace.update(file=path.name, sheet=None)
    if not path.is_file():
        raise ValueError(f"找不到 {source} 文件：{path}")
    if path.suffix.casefold() == ".csv":
        if "sheet" in spec:
            raise ValueError(f"{source} CSV 不支持指定工作表")
        with path.open("r", encoding="utf-8-sig", newline="") as stream:
            try:
                return _parse_rows(csv.reader(stream, strict=True), source, spec, trace, policy)
            except csv.Error as exc:
                raise ValueError(f"{source} CSV 无法解析：{exc}") from exc
    if path.suffix.casefold() != ".xlsx":
        raise ValueError(f"{source} 仅支持 .csv 或 .xlsx：{path}")
    try:
        book = load_workbook(path, read_only=True, data_only=False)
    except BadZipFile as exc:
        raise ValueError(f"{source} XLSX 文件损坏") from exc
    try:
        if "sheet" in spec and spec["sheet"] not in book.sheetnames:
            raise ValueError(f"{source} 指定工作表不存在")
        sheet = book[spec["sheet"]] if "sheet" in spec else book.active
        if not hasattr(sheet, "iter_rows"):
            raise ValueError(f"{source} 工作表不可读取")
        trace["sheet"] = sheet.title
        # Read actual XML rows even when an exporter supplied stale dimensions.
        sheet.reset_dimensions()
        return _parse_rows(sheet.iter_rows(values_only=True), source, spec, trace, policy)
    finally:
        book.close()


def _mark_duplicates(records: Iterable[Record], policy: Policy = Policy()) -> None:
    grouped: dict[tuple[str, str], list[Record]] = defaultdict(list)
    for record in records:
        for identifier in policy.identifiers:
            value = record.data[identifier]
            if value and identifier not in record.invalid:
                grouped[(identifier, value)].append(record)
    for (identifier, _), group in grouped.items():
        if len(group) > 1:
            for record in group:
                record.duplicate.append(identifier)


def _detail(record: Record, status: str, *, asset: Record | None = None,
            key: str = "", field_name: str = "", old: str = "",
            new: str = "", reason: str = "") -> dict[str, object]:
    return {
        "source": record.source, "source_row": record.source_row,
        "status": status, "matched_asset_row": asset.source_row if asset else "",
        "match_key": key, "asset_id": record.data.get("asset_id", ""),
        "serial_number": record.data.get("serial_number", ""),
        "management_ip": record.data.get("management_ip", ""), "bmc_ip": record.data.get("bmc_ip", ""),
        "field": field_name, "old_value": old, "new_value": new,
        "reason": reason,
    }


def _local_issues(record: Record, policy: Policy) -> list[dict[str, object]]:
    issues = [_detail(record, "INVALID", field_name=name,
                      new=record.data[name], reason="invalid_number" if policy.normalize.get(name) == "number" else "invalid_ip") for name in record.invalid]
    issues.extend(_detail(record, "DUPLICATE", field_name=name,
                          new=record.data[name], reason=f"duplicate_identifier_in_{record.source}")
                  for name in record.duplicate)
    return issues


def _audit_reference(record: Record, collected_rows: set[int], policy: Policy) -> list[dict[str, object]]:
    issues = _local_issues(record, policy)
    if issues:
        return issues
    if not any(record.data[name] for name in policy.identifiers):
        return [_detail(record, "MISSING", reason="no_identifier_in_assets")]
    if record.source_row not in collected_rows:
        return [_detail(record, "MISSING", reason="not_observed_in_collected")]
    return [_detail(record, "MATCHED", reason="reference_observed_by_collected")]


def _audit_candidate(record: Record, index: dict[str, dict[str, list[Record]]], policy: Policy) -> list[dict[str, object]]:
    issues = _local_issues(record, policy)
    if issues:
        return issues
    candidates: dict[str, list[Record]] = {}
    for name in policy.identifiers:
        value = record.data[name]
        if value:
            matches = index[name].get(value, [])
            if matches:
                candidates[name] = matches
    ambiguous = [(name, matches) for name, matches in candidates.items() if len(matches) > 1]
    if ambiguous:
        return [_detail(record, "DUPLICATE", field_name=name,
                        new=record.data[name], reason="identifier_ambiguous_in_assets")
                for name, _ in ambiguous]
    targets = {matches[0].source_row for matches in candidates.values()}
    if len(targets) > 1:
        return [_detail(record, "CONFLICT", field_name=name,
                        old=f"assets row {matches[0].source_row}",
                        new=record.data[name], reason="identifiers_point_to_different_assets")
                for name, matches in candidates.items()]
    if not targets:
        reason = "no_identifier" if not any(record.data[name] for name in policy.identifiers) else "no_asset_match"
        return [_detail(record, "MISSING", reason=reason)]
    key = next(name for name in policy.identifiers if name in candidates)
    asset = candidates[key][0]
    asset_issues = [_detail(record, "INVALID", asset=asset, key=key, field_name=name,
                            old=asset.data[name], new=record.data[name],
                            reason=("matched_asset_has_invalid_number"
                                    if policy.normalize.get(name) == "number" else "matched_asset_has_invalid_ip"))
                    for name in asset.invalid]
    asset_issues.extend(_detail(record, "DUPLICATE", asset=asset, key=key, field_name=name,
                                old=asset.data[name], new=record.data[name],
                                reason="matched_asset_has_duplicate_identifier")
                        for name in asset.duplicate)
    if asset_issues:
        return asset_issues
    differences = []
    for name in policy.fields:
        rule = policy.rules.get(name, {})
        if not rule.get("compare", True):
            continue
        new = record.data[name]
        old = asset.data[name]
        problem = _rule_problem(new, rule)
        if problem:
            differences.append(_detail(record, "CONFLICT", asset=asset, key=key, field_name=name,
                                       old=old, new=new, reason=problem))
        elif new and not _equal(old, new, rule):
            differences.append(_detail(record, "CONFLICT", asset=asset, key=key,
                                       field_name=name, old=old, new=new,
                                       reason="value_differs_from_assets"))
    return differences or [_detail(record, "MATCHED", asset=asset, key=key,
                                   reason="identifiers_and_present_fields_agree")]


def _safe(value: object) -> object:
    """Keep spreadsheet viewers from interpreting user-controlled text as formulas."""
    if isinstance(value, str):
        value = ILLEGAL_XML.sub(lambda match: f"\\u{ord(match.group()):04x}", value)
        if value.lstrip().startswith(("=", "+", "-", "@")) or value.startswith(("\t", "\r", "\n")):
            return "'" + value
    return value


def _write_csv(path: Path, rows: list[dict[str, object]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=REPORT_FIELDS)
        writer.writeheader()
        for row in rows:
            writer.writerow({name: _safe(row[name]) for name in REPORT_FIELDS})


def _write_workbook(path: Path, sections: dict[str, list[dict[str, object]]],
                    summary: dict[str, object]) -> None:
    book = Workbook(write_only=True)

    def start(title, fields, widths):
        sheet = book.create_sheet(title)
        sheet.freeze_panes = "A2"
        sheet.row_dimensions[1].height = 28
        for number, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(number)].width = width
        header = []
        for field_name in fields:
            cell = WriteOnlyCell(sheet, value=field_name)
            cell.fill = PatternFill("solid", fgColor="243B53")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            header.append(cell)
        sheet.append(header)
        return sheet

    first = start("Summary", ("metric", "value"), (36, 24))
    first.append(["input_rows", summary["input_rows"]])
    for source, count in summary["source_rows"].items():
        first.append([f"source_rows.{source}", count])
    for status, count in summary["status_counts"].items():
        first.append([f"primary_status.{status}", count])
    for status, count in summary["affected_row_counts"].items():
        first.append([f"affected_rows.{status}", count])
    for key, count in summary["collected_coverage"].items():
        first.append([key, count])
    for title, rows in sections.items():
        sheet = start(title, REPORT_FIELDS, (14, 13, 14, 19, 20, 22, 22, 21, 20, 20, 27, 27, 44))
        for row in rows:
            sheet.append([_safe(row[name]) for name in REPORT_FIELDS])
        sheet.auto_filter.ref = f"A1:M{len(rows) + 1}"
    book.save(path)


def run_audit(assets_path: Path, bm_path: Path, collected_path: Path,
              output_path: Path, *, config_path: Path | None = None) -> dict[str, object]:
    """Audit every data row, then generate Excel, CSV and machine-readable summary."""
    specs, policy = _config(config_path)
    paths = {"assets": assets_path, "bm": bm_path, "collected": collected_path}
    output = Path(output_path)
    destinations = {"matched.csv", "conflicts.csv", "missing.csv", "duplicates.csv",
                    "audit_result.xlsx", "summary.json", "report.html", "report.csv", "report.xlsx"}
    inputs = {Path(path).resolve() for path in paths.values()}
    if config_path:
        inputs.add(Path(config_path).resolve())
    if any((output / name).resolve() in inputs for name in destinations):
        raise ValueError("输出文件会覆盖输入，请更换输出目录")
    trace = {source: {} for source in paths}
    sources = {source: _read_rows(Path(path), source, specs.get(source, {}), trace[source], policy)
               for source, path in paths.items()}
    for records in sources.values():
        _mark_duplicates(records, policy)
    index: dict[str, dict[str, list[Record]]] = {name: defaultdict(list) for name in policy.identifiers}
    for asset in sources["assets"]:
        for name in policy.identifiers:
            value = asset.data[name]
            if value and name not in asset.invalid:
                index[name][value].append(asset)
    candidate_details: dict[str, dict[int, list[dict[str, object]]]] = {
        "bm": {}, "collected": {}
    }
    observed_collected: set[int] = set()
    for source in ("bm", "collected"):
        for record in sources[source]:
            rows = _audit_candidate(record, index, policy)
            candidate_details[source][record.source_row] = rows
            if source == "collected" and rows[0]["status"] in {"MATCHED", "CONFLICT"}:
                linked = rows[0]["matched_asset_row"]
                if isinstance(linked, int):
                    observed_collected.add(linked)
    details: list[dict[str, object]] = []
    row_status: Counter[str] = Counter()
    per_source: dict[str, Counter[str]] = {source: Counter() for source in sources}
    for source, records in sources.items():
        source_details = (
            [_audit_reference(record, observed_collected, policy) for record in records]
            if source == "assets" else None
        )
        for position, record in enumerate(records):
            if source_details is None:
                rows = candidate_details[source][record.source_row]
            else:
                rows = source_details[position]
            # A missing required value is a completeness finding, not a broken link.
            missing = [_detail(record, "MISSING", field_name=name, reason="required_value_missing")
                       for name in trace[source]["required"] if not record.data[name]]
            if missing:
                for item in missing:
                    for key in ("matched_asset_row", "match_key"):
                        item[key] = rows[0][key]
                rows = missing if rows[0]["status"] == "MATCHED" else rows + missing
            status = str(rows[0]["status"])
            row_status[status] += 1
            per_source[source][status] += 1
            if policy.report:
                for item in rows:
                    for name in policy.fields:
                        if name not in REPORT_FIELDS:
                            item[name] = record.data[name]
            details.extend(rows)
    ordered_statuses = ("MATCHED", "CONFLICT", "MISSING", "DUPLICATE", "INVALID")
    summary: dict[str, object] = {
        "source_layouts": trace,
        "reason_counts": dict(sorted(Counter(row["reason"] for row in details).items())),
        "input_rows": sum(map(len, sources.values())),
        "source_rows": {source: len(records) for source, records in sources.items()},
        "status_counts": {status: row_status[status] for status in ordered_statuses},
        "source_status_counts": {
            source: {status: counts[status] for status in ordered_statuses}
            for source, counts in per_source.items()
        },
        "detail_rows": len(details),
        "affected_row_counts": {
            status: len({(row["source"], row["source_row"])
                         for row in details if row["status"] == status})
            for status in ordered_statuses
        },
        "collected_coverage": {
            "assets_observed": len(observed_collected),
            "assets_unobserved": sum(
                1 for asset in sources["assets"]
                if not asset.invalid and not asset.duplicate
                and any(asset.data[name] for name in policy.identifiers)
                and asset.source_row not in observed_collected
            ),
        },
        "count_basis": "status_counts and source_status_counts count one primary status per input row (INVALID > DUPLICATE > CONFLICT > MISSING > MATCHED). affected_row_counts count distinct input rows per detail status and can overlap; detail_rows count all exported details.",
    }
    output.mkdir(parents=True, exist_ok=True)
    sections = {
        "Matched": [row for row in details if row["status"] == "MATCHED"],
        "Conflicts": [row for row in details if row["status"] in {"CONFLICT", "INVALID"}],
        "Missing": [row for row in details if row["status"] == "MISSING"],
        "Duplicates": [row for row in details if row["status"] == "DUPLICATE"],
    }
    if any(len(rows) >= 1048576 for rows in sections.values()):
        raise ValueError("单张明细表超过 Excel 行数限制，请拆分输入")
    _write_workbook(output / "audit_result.xlsx", sections, summary)
    for name, section in (("matched", "Matched"), ("conflicts", "Conflicts"),
                          ("missing", "Missing"), ("duplicates", "Duplicates")):
        _write_csv(output / f"{name}.csv", sections[section])
    (output / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2) + "\n",
                                          encoding="utf-8")
    if policy.report is not None:
        from .report_view import write_report
        write_report(output, policy.report, details)
    return summary
