import csv

import pytest

from src.report_view import validate_report, write_report


def test_view_uses_raw_filters_then_translates_and_escapes(tmp_path):
    spec = {"title": "Report <A>", "columns": {"host": "主机", "value": "值", "state": "状态"},
            "filter": {"state": ["failed"]}, "sort_by": ["host"], "group_by": "state",
            "labels": {"state": {"failed": "采集失败"}}, "note": "<script>1</script>"}
    rows = [{"host": "Z", "value": "=1+1", "state": "failed"},
            {"host": "A", "value": 0, "state": "failed"}, {"host": "B", "state": "observed"}]
    validate_report(spec, rows[0].keys())
    write_report(tmp_path, spec, rows)
    with (tmp_path / "report.csv").open(encoding="utf-8-sig", newline="") as stream:
        assert list(csv.reader(stream)) == [["主机", "值", "状态"], ["A", "0", "采集失败"], ["Z", "'=1+1", "采集失败"]]
    from openpyxl import load_workbook
    book = load_workbook(tmp_path / "report.xlsx", read_only=True)
    assert list(book.active.values) == [("主机", "值", "状态"), ("A", 0, "采集失败"), ("Z", "'=1+1", "采集失败")]
    book.close()
    page = (tmp_path / "report.html").read_text(encoding="utf8")
    assert "<script>" not in page and "状态 · 采集失败" in page and "Report &lt;A&gt;" in page
    assert rows[0]["value"] == "=1+1"
    write_report(tmp_path, spec, [])
    assert "没有符合" in (tmp_path / "report.html").read_text(encoding="utf8")


@pytest.mark.parametrize("bad", [{"columns": {}}, {"filter": {"state": "wrong"}},
                                 {"accent": "red;background:url(x)"}, {"group_by": "missing"},
                                 {"sort_by": ["absent"]}, {"columns": {"a": "x", "b": "X"}},
                                 {"labels": {"state": []}}])
def test_reject_bad_view_before_writing(bad):
    with pytest.raises(ValueError):
        validate_report({"columns": {"state": "状态"}, **bad}, ["a", "b", "state"])
