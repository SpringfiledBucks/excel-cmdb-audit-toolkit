# Excel / CMDB 资产核对

[English](README.en.md)

基于 Python 的多表资产核对工具。以资产台账为基准，关联 BMC 清单与现场采集数据，核对字段差异、缺失、重复和无效值，并保留可回查的来源行号。

## 快速开始

Python 3.10+，使用 openpyxl 读取和生成 XLSX。

```bash
python -m pip install -r requirements.txt
python audit.py --assets demo/custom-assets.csv --bm demo/custom-bm.csv --collected demo/custom-collected.csv --config demo/custom.json --output output/custom
```

打开 `output/custom/report.html`，同时可检查 `report.xlsx`、`report.csv` 和完整明细 `audit_result.xlsx`。

## 处理流程

```text
XLSX / CSV ──► normalize ──► identifier index ──► reconcile ──► report
```

- [`src/audit.py`](src/audit.py) 负责 XLSX/CSV 读取、字段映射、规范化和基于标识的基准表索引。多个标识指向不同资产时记录冲突，重复标识不强制匹配。
- 唯一匹配后执行类型清洗、允许值、数值容差等规则；主状态按输入行统计，字段级差异可一行多条。明细保留来源、原行号、对应基准行与新旧值。
- [`src/cli.py`](src/cli.py) 提供命令行入口；[`src/report_view.py`](src/report_view.py) 根据声明式模板筛选、排序、分组和渲染报告，原始核对结果独立保留。

## 演示

示例将内存 32 与 32.4 GiB 认作容差内匹配，而 64 与 62 GiB 超过 0.5 GiB 容差，记录为冲突。

![示例报告](docs/screenshots/custom-report.png)

## 测试与文档

```bash
python -m pytest -q
```

[验收记录](docs/verification.json)记载 14 项测试通过。测试覆盖字段映射、核对、模板和基准测试路径；记录含 12 行基础合成输入。不将样例结果视为实际生产台账的性能验收。

- [使用手册](docs/usage.md)
- [字段与核对规则](docs/customization.md)
- [报告模板](docs/report-template.md)
