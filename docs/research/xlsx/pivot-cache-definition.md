# 透视缓存定义、字段和共享项

Excel 可在没有记录 Part 时保留非零 `recordCount`，也可在没有共享值的字段上保存类型和数值范围。要判断文件实际存了什么，需要分别检查缓存定义、关系和记录 Part。

## 规范

使用 ECMA-376 第四版 Part 1 的正文与附录 A.2，以及 Part 4 的 Transitional SpreadsheetML Schema。关系与命名空间见 [工作簿透视缓存引用](pivot-caches.md)。

| 元素 | 条款与约束 |
| --- | --- |
| `pivotCacheDefinition` | §12.3.12、§18.10.1.67。依次要求 `cacheSource` 和 `cacheFields`。可通过 `r:id` 引用记录 Part。版本属性为无符号字节，`recordCount` 与 `missingItemsLimit` 为无符号整数。两套 Schema 都有 `refreshedDateIso`，只有 Transitional 有数值型 `refreshedDate` |
| `cacheSource` | §18.10.1.7。必填 `type` 为 worksheet、external、consolidation 或 scenario，`connectionId` 默认为 0。XSD 允许省略子元素，或从 `worksheetSource`、`consolidation`、`extLst` 中选一个。Office 的附加要求见[合并计算来源](pivot-consolidation.md) |
| `worksheetSource` | §18.10.1.95、§18.18.62。可提供 `sheet`、`ref`、`name` 和关系 ID。来源可以由名称指定 |
| `cacheFields`、`cacheField` | §18.10.1.4、§18.10.1.3。容器的 `count` 可省略。每个字段要求 `name`，可有共享项、分组、属性映射和扩展 |
| `sharedItems` | §18.10.1.90。即使没有子项也可声明字段类型与取值边界。字符串、错误、数值、布尔、日期和空值分别见 §18.10.1.85、.27、.60、.2、.21、.50。空值写作 `m`，其余类型需要 `v`。日期为 XML 日期时间 |

两套 Schema 的 `CT_PivotCacheDefinition` 都在 `cacheFields` 后依次允许缓存层次、KPI、元组缓存、计算项、计算成员、维度、度量组、映射和扩展列表，各至多一次。`CT_Missing`、`CT_Number`、`CT_String` 可带多组 `tpls`，`CT_Error` 至多一组。每组至少有一个带 `item` 的 `tpl`。`CT_Boolean` 和 `CT_DateTime` 只允许 `x` 子元素。

根节点的 `saveData`、`enableRefresh` 默认真，`refreshOnLoad`、`invalid`、`optimizeMemory`、`backgroundQuery`、`upgradeOnRefresh`、`tupleCache`、`supportSubquery`、`supportAdvancedDrill` 默认假。字段的 `uniqueList`、`databaseField` 默认真。共享项的 `containsSemiMixedTypes`、`containsNonDate`、`containsString` 默认真，其余布尔统计属性默认假。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生工作表来源

[三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx) 的第一份缓存定义中，Region 字段的共享项依次为 East、West、North。Product 存在空的 `sharedItems`。Amount 也没有共享值，却声明了数值、整数和 3 至 12 的范围。记录里的三个字段依次使用索引 `x`、字符串 `s`、数值 `n`，第一行分别为 0、Tea、7。

### 构造输入与刷新结果

以[原生制样](pivot-caches.md#原生制样)第 1 步保存的单表原件为母本，在独立副本上分别做以下变更。表中链接指向 Excel 保存并脱敏后的样张。打开时刷新只使用本工作簿的数据。

| 副本 | 输入 | Excel 对象读数与文件输出 |
| --- | --- | --- |
| [混合类型](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-cache-mixed.xlsx) | A2:A5 改为布尔真、−1.5、错误 #N/A、空白。设置 `refreshOnLoad="1"`、`missingItemsLimit="0"` | 透视表依次显示 TRUE、−1.5、#N/A、空白，金额为 7、12、3、4。共享项依次为 `b`、`n`、`e`、`m`，声明混合、空白和数字，最小及最大数值均为 −1.5 |
| [日期](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-cache-dates.xlsx) | A2:A5 改为 45002 至 45005，单元格格式 ID 为 14。设置与上行相同的刷新选项 | 读取到 2023 年 3 月 17 日至 20 日的四个日期。字段 `numFmtId="14"`，四个 `d` 为对应日期的零时。声明的 `minDate` 为 17 日零时，`maxDate` 为 **21 日零时**，晚于最后一个共享项一天 |
| [不保存记录](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-no-records.xlsx) | 通过 AppleScript 将 Sales 表首张透视表的 `save data` 设为 false | 重开后仍为 false，总计 26。定义有 `saveData="0"`、`recordCount="4"`，无根级 `r:id`，包内没有对应记录 Part。三个字段和共享项仍在 |

首次打开混合副本时立即读数仍为原有的三个地区，保存后也保留旧共享项。再次打开同一输入的独立副本时，读到四个新项目。验证这两个四项副本时，在读取和保存之前检查 B14 的总计已变为 26。仅凭 `refreshOnLoad="1"` 无法确认刷新已完成。日期字段声明的 `maxDate` 晚于最后一个共享项一天属于**规范未说明且为 Excel 特殊行为**，涉及日期区间语义解释时需维护者确认。

### 更改来源引用

在三表样张的两个独立副本中，分别修改第一份缓存定义的来源，保留既有记录。

- 改用 `ref="$A$1:$C$5"`，重存时变为 `ref="A1:C5"`，仍带 `sheet="Sales"`。
- 添加工作簿名称 SalesSource，定义为 `Sales!$A$1:$C$5`。用 `name="SalesSource"` 取代来源的 ref 和 sheet，重存仍只写 name。

两份副本中，Sales!B13 仍为 26，Excel 对象模型报告第一份缓存有 4 条记录。未刷新这两份副本，无法据此推断刷新时如何解析名称。

用 AppleScript 分别打开并保存三表样张、三个单表样张及两个变更来源的副本。六份文件重存后，逐份对比解包的 XML，九份缓存定义的 `cacheFields` 子树均与各自输入一致，工作簿中的 `cacheId` 均有变化。

## 未实测范围

日期边界的差异只在上述日期序列上验证，未确认其他时间精度、日期系统或分组下的行为。Windows、Web、Strict 原生文件、外部连接、OLAP、异常修复和大缓存资源占用均未实测。共享项格式、元组与成员属性映射仅核对了 Schema。
