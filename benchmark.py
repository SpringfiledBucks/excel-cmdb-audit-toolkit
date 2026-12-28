"""Measure the local audit on deterministic synthetic inputs (Python 3.10+)."""

from __future__ import annotations

import argparse
import csv
import ipaddress
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time

from openpyxl import Workbook

from src.audit import FIELDS, run_audit


def peak_working_set() -> int:
    """Peak resident working set in bytes for this process."""
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes

        class Counters(ctypes.Structure):
            _fields_ = [
                ("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
                *[(name, ctypes.c_size_t) for name in (
                    "PeakWorkingSetSize", "WorkingSetSize", "QuotaPeakPagedPoolUsage",
                    "QuotaPagedPoolUsage", "QuotaPeakNonPagedPoolUsage",
                    "QuotaNonPagedPoolUsage", "PagefileUsage", "PeakPagefileUsage"
                )],
            ]

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        psapi = ctypes.WinDLL("psapi", use_last_error=True)
        kernel.GetCurrentProcess.restype = wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes = [
            wintypes.HANDLE, ctypes.POINTER(Counters), wintypes.DWORD
        ]
        counters = Counters()
        counters.cb = ctypes.sizeof(counters)
        if not psapi.GetProcessMemoryInfo(kernel.GetCurrentProcess(), ctypes.byref(counters), counters.cb):
            raise ctypes.WinError(ctypes.get_last_error())
        return counters.PeakWorkingSetSize
    import resource

    peak = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    return int(peak if sys.platform == "darwin" else peak * 1024)


def make_inputs(directory: Path, size: int) -> dict[str, int]:
    """Write three inputs and return the expected primary status counts."""
    directory.mkdir(parents=True, exist_ok=True)
    book = Workbook(write_only=True)
    sheet = book.create_sheet("Assets")
    sheet.append(FIELDS)

    def asset(i: int) -> dict[str, str]:
        return {
            "asset_id": f"DEMO-A{i:07d}", "serial_number": f"DEMO-S{i:07d}",
            "management_ip": str(ipaddress.IPv6Address(int(ipaddress.IPv6Address("2001:db8::")) + i + 1)),
            "bmc_ip": str(ipaddress.IPv6Address(int(ipaddress.IPv6Address("2001:db8:1::")) + i + 1)),
            "model": "DEMO-M1",
        }

    for i in range(size):
        row = asset(i)
        sheet.append([row.get(field, "") for field in FIELDS])
    book.save(directory / "assets.xlsx")
    for name in ("bm", "collected"):
        with (directory / f"{name}.csv").open("w", encoding="utf-8", newline="") as stream:
            writer = csv.DictWriter(stream, fieldnames=FIELDS)
            writer.writeheader()
            for i in range(size):
                row = asset(i)
                if name == "collected":
                    mode = i % 10
                    if mode == 0:
                        row["model"] = "DEMO-M2"
                    elif mode == 1:
                        row["bmc_ip"] = "invalid-ip"
                    elif mode == 2:
                        row = {"asset_id": f"DEMO-UNKNOWN{i:07d}"}
                    elif mode == 4:
                        row = asset(i - 1)
                writer.writerow(row)
    expected = dict.fromkeys(("MATCHED", "CONFLICT", "MISSING", "DUPLICATE", "INVALID"), 0)
    observed = 0
    for i in range(size):
        mode = i % 10
        if mode in (1, 2) or (mode == 3 and i + 1 < size) or mode == 4:
            expected[{1: "INVALID", 2: "MISSING", 3: "DUPLICATE", 4: "DUPLICATE"}[mode]] += 1
        else:
            expected["CONFLICT" if mode == 0 else "MATCHED"] += 1
            observed += 1
    expected["MATCHED"] += size + observed  # all BMC rows and observed assets
    expected["MISSING"] += size - observed
    return expected


def measure(directory: Path) -> dict[str, object]:
    start = time.perf_counter()
    summary = run_audit(directory / "assets.xlsx", directory / "bm.csv",
                        directory / "collected.csv", directory / "report")
    elapsed = time.perf_counter() - start
    peak = peak_working_set()
    detail_rows = 0
    for name in ("matched", "conflicts", "missing", "duplicates"):
        with (directory / "report" / f"{name}.csv").open(encoding="utf-8-sig", newline="") as stream:
            detail_rows += sum(1 for _ in csv.DictReader(stream))
    if sum(summary["status_counts"].values()) != summary["input_rows"]:
        raise AssertionError("Primary counts do not conserve input rows")
    if detail_rows != summary["detail_rows"]:
        raise AssertionError("CSV rows do not match detail count")
    return {"elapsed_seconds": round(elapsed, 6), "peak_working_set_bytes": peak,
            "summary": summary, "csv_detail_rows": detail_rows}


def benchmark(sizes: list[int]) -> dict[str, object]:
    results = []
    for size in sizes:
        if size <= 0:
            raise ValueError("Sizes must be positive")
        with tempfile.TemporaryDirectory(prefix="cmdb-benchmark-") as temporary:
            directory = Path(temporary)
            expected = make_inputs(directory, size)
            process = subprocess.run(
                [sys.executable, str(Path(__file__).resolve()), "--worker", str(directory)],
                capture_output=True, text=True, encoding="utf-8", check=True, timeout=600,
            )
            result = json.loads(process.stdout)
            if result["summary"]["status_counts"] != expected:
                raise AssertionError(f"Unexpected status counts at size {size}: {result['summary']['status_counts']}")
            if result["summary"]["input_rows"] != 3 * size:
                raise AssertionError("Unexpected input row count")
            results.append({"assets": size, **result})
    return {
        "schema_version": 1,
        "python": sys.version.split()[0],
        "platform": sys.platform,
        "measurement": "Elapsed time covers run_audit including report writing. Peak working set covers the entire fresh worker process, including imports and validation setup.",
        "results": results,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--sizes", type=int, nargs="+", default=[100, 1000, 10000])
    parser.add_argument("--worker", type=Path, help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        print(json.dumps(measure(args.worker), ensure_ascii=True))
        return
    if args.output is None:
        parser.error("--output is required")
    result = benchmark(args.sizes)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(args.output)


if __name__ == "__main__":
    main()
