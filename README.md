# Excel / CMDB 资产核对

以资产台账为基准，把 BMC 清单和现场采集表里的同一台设备对齐，找出字段冲突、缺失、重复和无效值。核对明细保留来源表、原行号、基准值和采集值，方便回表修正。

## 运行示例

在项目根目录用 Python 3.10 或更高版本核对三份示例表。

```powershell
python -m pip install -r requirements.txt
python audit.py --assets demo/custom-assets.csv `
  --bm demo/custom-bm.csv --collected demo/custom-collected.csv `
  --config demo/custom.json --output output/custom
```

打开 `output/custom/report.html` 查看差异。`report.xlsx` 和 `report.csv` 使用同一套模板，`audit_result.xlsx` 保留完整核对明细。

## 换成自己的表和规则

1. 参照[资产台账](demo/custom-assets.csv)、[BMC 清单](demo/custom-bm.csv)和[现场采集表](demo/custom-collected.csv)准备 XLSX 或 UTF-8 CSV，替换命令中的三个文件路径。
2. 复制[核对配置](demo/custom.json)，把 `--config` 指向副本。修改后重新运行命令。

| 要改什么 | 配置方法 |
| --- | --- |
| 列名与字段 | 在 `fields` 添加字段，在 `sources` 下分别填写各表的 `columns`。示例把“内存GiB”“RAM”“内存”都映射为 `ram_gib`。 |
| 设备匹配 | 用 `identifiers` 指定关联字段。示例按资产编号 `asset_id` 匹配，也可用序列号 `serial_number`。 |
| 核对规则 | 用 `normalize` 统一大小写和数字格式。在 `rules` 中用 `allowed` 限定取值，用 `tolerance` 设置数值容差。将 `ram_gib` 的容差改为 `2`，即可接受相差 2 GiB 的记录。 |
| 报告 | 在 `report` 中改标题、列名和顺序，用 `filter` 筛选异常，用 `group_by` 按机房区或结论分组。 |

[字段和核对规则详解](docs/customization.md) · [报告模板](docs/report-template.md)

## 示例报告

内存容差为 0.5 GiB。DEMO-01 的 32 与 32.4 GiB 在容差内。DEMO-02 的台账为 64 GiB，实测 62 GiB，报告将这条差异列为冲突。

![资产核对报告，列出内存差异、操作系统取值冲突和台账缺失](docs/screenshots/custom-report.png)
