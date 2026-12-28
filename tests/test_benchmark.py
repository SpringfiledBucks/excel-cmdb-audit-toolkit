import json
import subprocess
import sys
from pathlib import Path

import pytest

from benchmark import benchmark, peak_working_set


ROOT = Path(__file__).resolve().parents[1]


@pytest.mark.parametrize("size", [1, 4, 5, 10, 23])
def test_synthetic_benchmark_counts(size):
    result = benchmark([size])["results"][0]
    assert result["assets"] == size
    assert result["summary"]["input_rows"] == size * 3
    assert sum(result["summary"]["status_counts"].values()) == size * 3
    assert result["csv_detail_rows"] == result["summary"]["detail_rows"]
    assert result["elapsed_seconds"] > 0
    assert result["peak_working_set_bytes"] > 0


def test_cli_writes_json(tmp_path):
    output = tmp_path / "result.json"
    subprocess.run([sys.executable, str(ROOT / "benchmark.py"), "--output", str(output),
                    "--sizes", "10"], cwd=ROOT, check=True, capture_output=True)
    result = json.loads(output.read_text(encoding="utf-8"))
    assert result["schema_version"] == 1
    assert result["results"][0]["summary"]["status_counts"] == {
        "MATCHED": 21, "CONFLICT": 1, "MISSING": 5, "DUPLICATE": 2, "INVALID": 1,
    }


def test_rejects_nonpositive_sizes():
    with pytest.raises(ValueError):
        benchmark([0])


def test_peak_is_positive():
    assert peak_working_set() > 0
