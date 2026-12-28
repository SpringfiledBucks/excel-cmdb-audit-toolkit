from pathlib import Path
import csv
import json

import pytest
from openpyxl import Workbook, load_workbook

from src.audit import run_audit


def inputs(tmp_path, spec, content="serial_number,model\nsn1,m1\n"):
    book = Workbook()
    book.active.append(["ignore"])
    sheet = book.create_sheet("台账")
    sheet.append(["合成"])
    sheet.append(["编号", " SN ", "management_ip", "model"])
    sheet.append(["001", "SN1", "2001:db8::1", "M1"])
    assets = tmp_path / "test.xlsx"
    book.save(assets)
    bm = tmp_path / "bm.csv"
    bm.write_text("asset_id\n", encoding="utf-8")
    collected = tmp_path / "collected.csv"
    collected.write_text(content, encoding="utf-8-sig")
    config = tmp_path / "spec.json"
    options = {"assets": {"header_row": 2, "sheet": "台账",
                          "columns": {"asset_id": "编号", "serial_number": "sn"}}}
    config.write_text(json.dumps({"version": "1", "sources": {**options, **spec}}), encoding="utf-8")
    return run_audit(assets, bm, collected, tmp_path / "out", config_path=config)


def test_sheet_and_required_missing(tmp_path):
    summary = inputs(tmp_path, {"collected": {"required": ["model"]}},
                     "asset_id,management_ip,model\n001,2001:0db8:0::1, NULL \n")
    assert summary["source_layouts"]["assets"]["sheet"] == "台账"
    assert summary["source_layouts"]["assets"]["columns"]["serial_number"] == " SN "
    assert summary["status_counts"]["MISSING"] == 1
    assert summary["collected_coverage"]["assets_observed"] == 1
    with (tmp_path / "out/missing.csv").open(encoding="utf-8-sig") as stream:
        row, = csv.DictReader(stream)
    assert (row["source_row"], row["matched_asset_row"], row["field"]) == ("2", "3", "model")
    assert row["reason"] == "required_value_missing" and row["asset_id"] == "001"


def test_primary_priority_and_repeatability(tmp_path):
    def run():
        return inputs(tmp_path, {"collected": {"required": ["model"]}},
                      "serial_number,model,management_ip\nsn1,-,invalid\n")
    summary = run()
    reports = {p: p.read_bytes() for p in (tmp_path / "out").glob("*.csv")}
    assert run() == summary and all(p.read_bytes() == data for p, data in reports.items())
    assert summary["affected_row_counts"]["MISSING"] == 2
    assert summary["status_counts"]["MISSING"] == 1
    assert summary["status_counts"]["INVALID"] == 1


@pytest.mark.parametrize("bad", [
    {"unknown": {}}, {"assets": {"sheet": "台帐"}}, {"collected": {"sheet": "Sheet"}},
    {"bm": {"header_row": True}}, {"bm": {"header_row": 8}}, {"bm": {"columns": []}},
    {"bm": {"columns": {"asset_id": "typo"}}}, {"bm": {"columns": {"typo": "asset_id"}}},
    {"bm": {"columns": {"asset_id": "x", "model": " X "}}}, {"bm": {"required": ["model"]}},
    {"collected": {"columns": {"model": "serial_number"}}}, {"assets": {"header": 1}},
])
def test_reject_invalid_layout_before_output(tmp_path, bad):
    with pytest.raises(ValueError):
        inputs(tmp_path, bad)
    assert not (tmp_path / "out").exists()


@pytest.mark.parametrize("text", ['{"version":"1","version":"1","sources":{}}',
                                  '{"version":"2","sources":{}}', "[]"])
def test_reject_unknown_or_duplicate_config_keys(tmp_path, text):
    config = tmp_path / "bad.json"
    config.write_text(text, encoding="utf-8")
    with pytest.raises(ValueError, match="配置"):
        run_audit(config, config, config, tmp_path, config_path=config)


def test_mapped_demo(tmp_path):
    demo = Path(__file__).resolve().parents[1] / "demo"
    summary = run_audit(demo / "assets.xlsx", demo / "bm.xlsx", demo / "mapped.csv", tmp_path,
                        config_path=demo / "mapping.json")
    assert summary["reason_counts"]["required_value_missing"] == 1
    assert summary["collected_coverage"]["assets_observed"] == 3
    book = load_workbook(tmp_path / "audit_result.xlsx", read_only=True)
    assert list(book["Missing"].values)[-1][1] == 5
    book.close()


def test_refuse_overwriting_input(tmp_path):
    source = tmp_path / "missing.csv"
    content = "asset_id\nDEMO-001\n"
    source.write_text(content, encoding="utf-8")
    with pytest.raises(ValueError, match="覆盖输入"):
        run_audit(source, source, source, tmp_path)
    assert source.read_text(encoding="utf-8") == content
