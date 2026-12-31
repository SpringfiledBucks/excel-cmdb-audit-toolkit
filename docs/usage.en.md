# User guide

[中文手册](usage.md) · [Project README](../README.en.md)

## Running the audit

Install the requirements and run the sample command in the repository root:

```bash
python -m pip install -r requirements.txt
python audit.py --assets demo/custom-assets.csv --bm demo/custom-bm.csv --collected demo/custom-collected.csv --config demo/custom.json --output output/custom
```

Open the HTML report. Excel and CSV views use the same report template; audit_result.xlsx preserves the complete reconciliation details.

## Configure your inputs

Prepare the [asset register](../demo/custom-assets.csv), [BMC inventory](../demo/custom-bm.csv), and [collected data](../demo/custom-collected.csv) as XLSX or UTF-8 CSV. Copy [the example configuration](../demo/custom.json) and specify the actual source files. Use configuration version "2".

| Section | Purpose |
| --- | --- |
| fields, sources | Define additional normalized fields and map source column names; specify sheets, header rows and required fields as needed. |
| identifiers | Ordered identity keys, such as asset_id or serial_number. An ambiguous key or different reference rows produces a duplicate or conflict record. |
| normalize | Normalize case, whitespace, finite numeric values or IP addresses. Preserve leading-zero identifiers as text. |
| rules | Compare normalized source values, optionally using allowed values, min/max or absolute tolerance. |
| report | Define visible columns, headings, filter, grouping and order without changing raw audit results. |

A missing required column or value is reported; invalid numbers or IP addresses are not silently repaired. A field not supplied and not required is skipped. Nonmatching and conflicting identifiers retain their evidence.

See [the detailed configuration reference](customization.md) and [report templates](report-template.md) for the exact supported keys. These references are currently in Chinese.

## Example and verification

The custom sample compares memory values against a 0.5 GiB tolerance and illustrates a missing asset and an invalid allowed-value check. Inspect the [report screenshot](screenshots/custom-report.png). For reproduction and test counts see [verification.json](verification.json).
