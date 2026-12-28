# 自定义报告

复制 [demo/custom.json](../demo/custom.json)，修改 `report` 后按 README 演示命令运行。每次额外生成 report.xlsx、 `report.html` 和 `report.csv`。三份文件使用相同的筛选、排序、列名和显示文本。完整结果保存在原始输出中。

| 选项 | 用法 |
| --- | --- |
| columns | 必填。按书写顺序列出要显示的字段和表头，删去某项即可隐藏该列 |
| title、note | 报告标题与副标题 |
| filter | 按原始值筛选。同一字段多个值匹配任意一个即可，不同字段需要同时满足 |
| group_by | HTML 按指定字段分组。CSV 保留分组顺序 |
| sort_by | 按字段列表依次进行文本升序排列，分组字段优先 |
| labels | 在筛选后把指定字段的原值替换为便于阅读的文字 |
| accent | HTML 页首色条，使用六位颜色代码，例如 `#087c76` |

例如，只看两台设备时，可将下列对象放在 `report` 中。导出的表头从左至右为“资产编号、检查项、原因”。筛选、排序和显示名转换均取自本次数据，模板按纯文本处理。

```json
{
  "title": "重点资产复核",
  "note": "由值班人员复核",
  "columns": {"asset_id": "资产编号", "field": "检查项", "reason": "原因"},
  "filter": {"asset_id": ["DEMO-SERVER-01", "demo-server-01", "DEMO-SERVER-04", "demo-server-04"]},
  "group_by": "asset_id",
  "sort_by": ["field"],
  "labels": {"field": {"serial_number": "序列号", "model": "型号"}},
  "accent": "#215989"
}
```

请把示例编号改为实际报告中的值。筛选区分大小写，数字按文本填写。Excel 核对的主状态列为 `status`，采集工具的字段状态列为 `state`。筛选结果为空时 HTML 显示提示，CSV 保留表头。
