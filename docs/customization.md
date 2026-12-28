# 自定义资产核对

## 快速运行

在仓库根目录执行

~~~powershell
python audit.py --assets demo/custom-assets.csv --bm demo/custom-bm.csv --collected demo/custom-collected.csv --config demo/custom.json --output output/custom
~~~

示例以资产编号关联三份合成表。32 与 32.4 GiB 的差值在容差内，64 与 62 GiB 超出容差，第三台系统不在允许值中，第四台未在基准表找到。报告位于 output/custom，包含原始核对明细和按模板生成的 HTML、CSV 和 XLSX。

## 配置文件

version 填字符串 "2"。sources、sheet、header_row、columns 和 required 沿用版本 1 的格式。字段名称区分配置中的标准名和输入表中的列名。

| 配置项 | 用法 |
| --- | --- |
| fields | 新增字段名数组，使用小写字母、数字和下划线，首位为字母。内置字段自动可用 |
| identifiers | 关联字段数组，顺序决定报告使用的首选匹配键。多个标识指向不同基准行时报告冲突，重复标识报告重复 |
| normalize | 字段到清洗方式的映射。default 使用内置规则，text 和 strip 去首尾空白，upper 转大写，lower 转小写，casefold 用于不区分大小写，number 转有限数值文本，ip 规范化 IP |
| rules | 字段到规则对象的映射。未配置字段按清洗后的值精确比较 |
| report | 可选报告模板，使用明细字段及新增字段作为列。详见 [报告模板](report-template.md) |

内置字段包括 asset_id、device_type、vendor、model、status、location、management_ip、business_ip、bmc_ip、serial_number、project。新增字段不得与内置字段或报告保留字段重名。输入的空白、null、none、nan、n/a、na 和单个短横线视为空值。编号带前导零时应以文本保存。

## 核对规则

每个规则对象可包含下列设置。

| 选项 | 示例 | 含义 |
| --- | --- | --- |
| compare | false | 跳过该字段的值比较及规则检查，默认 true |
| ignore_case | true | 比较文本及允许值时忽略大小写 |
| tolerance | 0.5 | 数值差的绝对值不超过 0.5 时匹配 |
| allowed | ["linux", "windows"] | 采集值须在允许列表内 |
| min、max | 1、4096 | 采集数值的闭区间上下限，可分别设置 |

规则在唯一关联到基准的候选行上执行。允许值和上下限针对清洗后的采集值检查，超限和比较差异记录为 CONFLICT。数值或 IP 清洗失败记录为 INVALID。required 同时检查列是否存在和每行是否有值。缺值记录为 MISSING，已有其他差异时保留全部明细。字段未提供且未列为必填时跳过比较。跨资产标识冲突会保留相关行号和原因。

每条差异保留 source、source_row、matched_asset_row、field、old_value、new_value、reason。report 中自定义字段列取当前来源行清洗后的值。主状态按输入行统计，明细可能一行多条。完整计数见 summary.json。

可先复制 [示例配置](../demo/custom.json) 修改，再使用自己的 CSV 或 XLSX。建议为每次运行指定独立输出目录。
