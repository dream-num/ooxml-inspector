# 透视缓存字段分组

Excel 在地区分组中用三个索引把三个共享项映射到两个分组项。按数值或日期分组时，缓存还保存范围边界以及透视表当前未显示的标签。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.3 将 `fieldGroup` 放在 `cacheField` 的 `sharedItems` 之后、`mpMap` 之前，最多出现一次。Part 1 附录 A.2 与 Part 4 对以下类型的定义一致，命名空间见[工作簿透视缓存引用](pivot-caches.md)。

| 声明 | 正文与 XSD |
| --- | --- |
| `fieldGroup`（§18.10.1.30） | `par` 和 `base` 为可选无符号整数，分别引用父字段和基字段。`CT_FieldGroup` 依次允许 `rangePr`、`discretePr`、`groupItems` 各零到一次 |
| `rangePr`（§18.10.1.78、§18.18.38） | 属性均可省略。`groupBy` 默认为 `range`，其余取值为 `seconds`、`minutes`、`hours`、`days`、`months`、`quarters`、`years`。`autoStart`、`autoEnd` 默认为真。`startNum`、`endNum`、`groupInterval` 为双精度数，步长默认为 1。`startDate`、`endDate` 为 XML 日期时间 |
| `discretePr`（§18.10.1.26、§18.10.1.97） | 至少一个 `x`，类型为 `CT_Index`，必填无符号整数 `v`。容器可声明无符号整数 `count` |
| `groupItems`（§18.10.1.38） | 至少一项，可混排 `m`、`n`、`b`、`e`、`s`、`d`，类型与[共享项](pivot-cache-definition.md)一致。容器可声明无符号整数 `count` |

[MS-OI29500 §2.1.757](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/98b3cb48-ba2d-4108-89aa-b8ea451e0d93) 收紧了 XSD 允许的组合。Office 要求 `rangePr` 与 `discretePr` 互斥，出现其中之一就要有非空的 `groupItems`。`rangePr` 的单位为 `range` 时不得声明 `par`。

[§2.1.791](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/26ccde01-7f1e-47eb-9973-80dad81e6e0e) 要求起点小于终点，数值与日期边界不可混用。步长须为正数。单位不是 `range` 时，步长须为小于 32768 的整数，且至少给出一个日期边界。Office 用共享项推算省略的边界。

根据[§2.1.754](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/9cd9d702-2032-4faa-8243-174a28700755)，每个基字段共享项对应一个 `discretePr/x`，`v` 是从零开始的分组项索引。尽管 §18.10.1.38 标题含 OLAP，[§2.1.763](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2036ae8e-2a23-494b-8998-7f8f6400f5a7) 明确指出 Office 的 `groupItems` 不适用于 OLAP 透视表。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[不保存源记录的工作簿](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-no-records.xlsx)中刷新 Sales 表的透视表。A10:A11 显示 East、North，金额各为 10、4。通过 AppleScript 对该区域执行 `group`，得到[地区分组样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-groups-discrete.xlsx)。B10 的“数据组1”小计为 14，B15 总计为 26。

在 `xl/pivotCache/pivotCacheDefinition1.xml` 中，Region 的 `fieldGroup` 只含 `par="3"`。第四个字段 Region2 声明 `base="0"`，两个分组项依次为 West、数据组1。按共享项顺序读取 `discretePr` 得到以下映射。

| Region 共享项 | `x/@v` | Region2 分组项 |
| --- | --- | --- |
| East | 1 | 数据组1 |
| West | 0 | West |
| North | 1 | 数据组1 |

### 边界输入读取与重存

**月份步长与 MS-OI29500 不一致**。在[日期分组样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-groups-calendar.xlsx)中将 `refreshOnLoad` 设为 0，重存对照件后确认月份步长仍省略。另从关闭刷新的副本出发，每次只给 `groupBy="months"` 的 `rangePr` 增加 `groupInterval`，未刷新透视表。

32767、32768、32769 重存后原样保留。[输入 032768 的重存件](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-group-interval.xlsx)写为 32768。将 32768 的输出再次重存，数值不变。32768 和 32769 超出 §2.1.791 的上限，仍符合 XSD 的 `double` 类型。输入 0 或 1.5 时 Excel 提示恢复，均选择“否”，没有重存结果。

**日期分组**。在[日期输入](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-cache-dates.xlsx)的 Sales 表对 A10 执行 `group`，只选月和年。[保存结果](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-groups-calendar.xlsx)显示 2023年、3月、总计，B10:B12 均为 26。Region 声明 `par="4"`，月、年字段都声明 `base="0"`。两者的 `rangePr` 分别写出 `months` 和 `years`，边界均为 `2023-03-17T00:00:00` 和 `2023-03-21T00:00:00`。月分组有 14 项，年分组有 3 项，均含两端的界外标签。

**数值分组**。在同一份不保存源记录的工作簿副本中将 Sales!A2:A5 改为 3、7、9、13，刷新后对 A10 执行 `group range "A10" of sh start 0 end 15 by 5`，AppleScript 返回参数错误（−50）。另取副本重复改值和刷新，分别指定全部为假的 `periods` 或省略参数也返回 −50。该副本保存后，共享项中仍有带 `u="1"` 的 East、West、North。

在原始输入的缓存定义根元素上加 `missingItemsLimit="0"`，重复改值、刷新及指定步长的调用，返回真。[保存结果](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-groups-numeric.xlsx)的 A10:A12 为 0-4、5-9、10-15，B10:B12 为 7、15、4，总计 26。Region 写出 `base="0"`，`rangePr` 省略 `groupBy`，写出 `autoStart="0" autoEnd="0" startNum="0" endNum="15" groupInterval="5"`。五个分组项还包括 `<0` 和 `>15`。

**重存对照**。三份分组样张脱敏后分别用 Excel 再次保存，逐字段比较，`fieldGroup` 子树均保持一致。用 openpyxl 3.1.3 读取地区分组时出现 `TypeError`（`from_tree()` 缺少参数 `node`），未能另存。另存数值分组时补出 `groupBy="range"`，另存日期分组时补出 `autoStart="1" autoEnd="1" groupInterval="1"`。再用 Excel 重存这两份文件，上述属性又被省略。

**缺失分组项**。从数值分组副本的缓存定义中只删除 `groupItems`，保留 `rangePr`。Excel 打开时提示部分内容有问题并询问是否恢复。选择“否”，未取得修复后的文件。

## 未实测范围

未实测 Windows、网页版、其他 Excel 版本、Strict 原生写出、OLAP、其他日期单位、跨时区边界及恢复结果。范围与离散分组同时出现、数值分组带父字段等组合仅核对了规范，未在 Excel 中逐项测试。大步长仅在月份分组上重存过，未实测其他单位的大步长或刷新后的分组结果。
