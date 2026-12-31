# Excel / CMDB Audit Toolkit

[简体中文](README.md)

A Python toolkit for reconciling an asset register against BMC inventories and collected data. It normalizes heterogeneous spreadsheets, resolves device identities and records field-level discrepancies with source-row provenance.

## Quick start

Python 3.10+ with openpyxl for XLSX input and output.

```bash
python -m pip install -r requirements.txt
python audit.py --assets demo/custom-assets.csv --bm demo/custom-bm.csv --collected demo/custom-collected.csv --config demo/custom.json --output output/custom
```

Open `output/custom/report.html` (currently in Chinese). The demo also writes `report.xlsx`, `report.csv` and full audit details in `audit_result.xlsx`.

## Architecture

```text
XLSX / CSV ──► normalize ──► identifier index ──► reconcile ──► report
```

- [`src/audit.py`](src/audit.py) reads XLSX/CSV rows, maps and normalizes fields, builds identifier indexes and reconciles records against the asset register. Conflicting identifiers and ambiguous duplicate keys are reported rather than forced into a match.
- Once an asset is uniquely matched, field rules check normalized values, allowed values and numeric tolerances. Row-level status counts are independent of field-level differences. Evidence includes source and reference row numbers, match key and old/new values.
- [`src/cli.py`](src/cli.py) exposes the CLI; [`src/report_view.py`](src/report_view.py) renders declarative report views with filtering, grouping and sorting independently of the full audit results.

## Example

The synthetic example accepts 32 versus 32.4 GiB within a 0.5 GiB tolerance, but records 64 versus 62 GiB as a conflict.

![Sample report](docs/screenshots/custom-report.png)

## Tests and documentation

```bash
python -m pytest -q
```

The [recorded verification](docs/verification.json) reports 14 passing tests. The recorded checks cover mapping, reconciliation, report templates and benchmark paths. The basic acceptance example contains 12 synthetic input rows; it is not a production-data performance certification.

- [User guide](docs/usage.en.md)
- [Field and reconciliation rules](docs/customization.md) (Chinese)
- [Report templates](docs/report-template.md) (Chinese)
