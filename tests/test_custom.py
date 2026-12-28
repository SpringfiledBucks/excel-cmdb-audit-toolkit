import csv
import json
from pathlib import Path

import pytest

from src.audit import run_audit

DEMO = Path(__file__).resolve().parents[1] / "demo"


def read(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def run_demo(out, config=None):
    return run_audit(DEMO / "custom-assets.csv", DEMO / "custom-bm.csv",
                     DEMO / "custom-collected.csv", out,
                     config_path=config or DEMO / "custom.json")


def test_custom_demo_and_report(tmp_path):
    summary = run_demo(tmp_path)
    assert summary["input_rows"] == sum(summary["status_counts"].values()) == 10
    assert summary["status_counts"] == dict(MATCHED=7, CONFLICT=2, MISSING=1, DUPLICATE=0, INVALID=0)
    conflicts = read(tmp_path / "conflicts.csv")
    assert {(r["asset_id"], r["field"], r["reason"]) for r in conflicts} == {
        ("DEMO-02", "ram_gib", "value_differs_from_assets"),
        ("DEMO-03", "os_name", "value_not_allowed")}
    assert read(tmp_path / "report.csv")[0]["机房区"] in ("B", "C")
    assert "资产核对异常" in (tmp_path / "report.html").read_text(encoding="utf8")
    assert summary["detail_rows"] == sum(len(read(tmp_path / (name + ".csv")))
                                         for name in ("matched", "conflicts", "missing", "duplicates"))


@pytest.mark.parametrize("change", [
    {"fields": ["bad name"]}, {"fields": ["asset_id"]}, {"fields": ["field"]},
    {"identifiers": []}, {"identifiers": ["absent"]}, {"normalize": {"ram_gib": "bad"}},
    {"rules": {"ram_gib": {"tolerance": -1}}}, {"rules": {"ram_gib": {"min": 5, "max": 2}}},
    {"rules": {"os_name": {"allowed": []}}}, {"rules": {"os_name": {"compare": "false"}}},
    {"rules": {"os_name": {"unknown": True}}}, {"report": {"columns": {"unknown": "x"}}},
])
def test_invalid_configuration(tmp_path, change):
    config = json.loads((DEMO / "custom.json").read_text(encoding="utf8"))
    config.update(change)
    path = tmp_path / "config.json"
    path.write_text(json.dumps(config), encoding="utf8")
    with pytest.raises(ValueError):
        run_demo(tmp_path / "out", path)
    assert not (tmp_path / "out").exists()


def test_rules_are_per_run_and_tolerance_inclusive(tmp_path):
    config = json.loads((DEMO / "custom.json").read_text(encoding="utf8"))
    config["rules"]["ram_gib"]["tolerance"] = 2
    config["rules"]["os_name"]["allowed"] = ["linux", "windows", "other"]
    path = tmp_path / "config.json"
    path.write_text(json.dumps(config), encoding="utf8")
    relaxed = run_demo(tmp_path / "relaxed", path)
    strict = run_demo(tmp_path / "strict")
    assert relaxed["status_counts"]["CONFLICT"] == 1
    assert [(r["field"], r["reason"]) for r in read(tmp_path / "relaxed/conflicts.csv")] == [
        ("os_name", "value_differs_from_assets")]
    assert strict["status_counts"]["CONFLICT"] == 2


def test_range_and_bad_number(tmp_path):
    config = json.loads((DEMO / "custom.json").read_text(encoding="utf8"))
    config["rules"]["ram_gib"]["max"] = 30
    path = tmp_path / "config.json"
    path.write_text(json.dumps(config), encoding="utf8")
    run_demo(tmp_path / "range", path)
    assert "above_maximum" in {r["reason"] for r in read(tmp_path / "range/conflicts.csv")}
    collected = tmp_path / "collected.csv"
    collected.write_text("设备,操作系统,内存,区域\nDEMO-01,Linux,invalid,A\n", encoding="utf8")
    result = run_audit(DEMO / "custom-assets.csv", DEMO / "custom-bm.csv", collected,
                       tmp_path / "invalid", config_path=path)
    assert result["status_counts"]["INVALID"] == 1
    assert any(r["reason"] == "invalid_number" for r in read(tmp_path / "invalid/conflicts.csv"))


def test_custom_identifier_and_compare_switch(tmp_path):
    config = json.loads((DEMO / "custom.json").read_text(encoding="utf8"))
    config["identifiers"] = ["rack_zone"]
    config["rules"]["ram_gib"]["compare"] = False
    path = tmp_path / "config.json"
    path.write_text(json.dumps(config), encoding="utf8")
    run_demo(tmp_path / "out", path)
    conflicts = read(tmp_path / "out/conflicts.csv")
    assert all(r["field"] != "ram_gib" for r in conflicts)
    assert any(r["match_key"] == "rack_zone" for r in conflicts)


def test_decimal_tolerance_boundary(tmp_path):
    assets = tmp_path / "assets.csv"
    bm = tmp_path / "bm.csv"
    collected = tmp_path / "collected.csv"
    assets.write_text("asset_id,ram_gib\nA,0.1\n", encoding="utf8")
    bm.write_text("asset_id,ram_gib\nA,0.1\n", encoding="utf8")
    collected.write_text("asset_id,ram_gib\nA,0.4\n", encoding="utf8")
    config = tmp_path / "config.json"
    config.write_text(json.dumps({"version": "2", "fields": ["ram_gib"], "identifiers": ["asset_id"],
                                  "normalize": {"ram_gib": "number"},
                                  "rules": {"ram_gib": {"tolerance": 0.3}}, "sources": {}}), encoding="utf8")
    result = run_audit(assets, bm, collected, tmp_path / "out", config_path=config)
    assert result["status_counts"]["CONFLICT"] == 0
    collected.write_text("asset_id,ram_gib\nA,0.4001\n", encoding="utf8")
    result = run_audit(assets, bm, collected, tmp_path / "out2", config_path=config)
    assert result["status_counts"]["CONFLICT"] == 1
