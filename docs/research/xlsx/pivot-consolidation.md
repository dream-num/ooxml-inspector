# 透视缓存的合并计算来源

同一页字段可以包含两个同名的页项。Excel 在来源区域上写出不同的页项索引，即使对应缓存字段的共享项只保留一个值。检查区域与页项的对应关系时，需要区分这两份列表。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.7、§18.18.75 将 `consolidation` 定义为合并多块区域的缓存来源。Strict 与 Transitional 两份 `sml.xsd` 中，从 `CT_CacheSource` 到 `CT_RangeSet` 的相关结构相同。命名空间与关系见[工作簿透视缓存引用](pivot-caches.md)。

| 元素 | 正文条款与 XSD 约束 |
| --- | --- |
| `consolidation` | §18.10.1.20。先是可选的 `pages`，再是必填的 `rangeSets`。布尔属性 `autoPage` 默认真，表示自动生成页字段 |
| `pages`、`page`、`pageItem` | §18.10.1.65、.61、.64。容器有 1 至 4 个页字段，每个字段可有零个或多个页项。每项的 `name` 必填，类型为 `ST_Xstring` |
| `rangeSets`、`rangeSet` | §18.10.1.80、.79。至少一个来源。可选的 `i1` 至 `i4` 是各页字段的项目索引，类型为 `unsignedInt`，正文示例从 0 开始。可选的 `ref` 是 `ST_Ref`，`name` 和 `sheet` 为 `ST_Xstring`，`r:id` 为关系 ID |

`pages`、`page` 和 `rangeSets` 的 `count` 均为可选的 `unsignedInt`。XSD 没有依据计数限制索引，也没有将来源类型与子元素绑定。

Office 另有以下约束。

- [MS-OI29500 §2.1.743](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/4aff486b-66ff-4a1e-a852-9ea51026f79f) 要求来源类型为 `consolidation` 时包含同名子元素，类型为 `worksheet` 时包含 `worksheetSource`。
- [§2.1.792](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a9b7cdf8-64e5-47c9-950d-ebe253c5c82e) 规定同一来源的 `name` 和 `ref` 互斥。Office 根据 `pages.count` 限制允许出现的索引，并要求每个索引小于对应页字段的 `count`。该节还限制工作表名的长度与字符。
- [§2.1.781](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/4027d9f9-ded6-4b99-a614-1ebec23feece) 按缓存的 `createdVersion` 限制页项名称长度，低于 3 时上限为 255 个字符，否则为 32767 个字符。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[公式母本](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)的 Sheet1 上写入两块区域。G1:I3 和 G6:I8 的表头均为 Region、Tea、Coffee，行名均为 East、West。第一块两行数值为 10、30 和 22、40，第二块为 5、7 和 20、9。

在两个独立副本上用 VBA [Worksheet.PivotTableWizard](https://learn.microsoft.com/en-us/office/vba/api/Excel.Worksheet.PivotTableWizard) 选择 `xlConsolidation`，目标为 G15，透视表名为 RegionalTotals。`SourceData` 由两组数组组成，各组首项分别是 `Sheet1!R1C7:R3C9` 和 `Sheet1!R6C7:R8C9`，其余项指定页项名称。

| 样张与参数 | `consolidation` 与页项 | `rangeSet` 的索引 |
| --- | --- | --- |
| [自动分页](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-consolidation-auto.xlsx)，`AutoPage=True`，每组追加一个空字符串 | 省略 `autoPage`。一个页字段，名称依次为项1、项2 | `i1` 依次为 0、1，省略 `i2` 至 `i4` |
| [手工分页](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-consolidation-labels.xlsx)，`AutoPage=False`，两组分别追加 Jan、Q1 和 Feb、Q1 | `autoPage="0"`。第一字段为 Jan、Feb，第二字段为 Q1、Q1。第二字段对应的 `sharedItems` 只有一个 Q1 | 第一块的 `i1`、`i2` 都为 0，第二块均为 1 |

两份文件都写出 `rangeSets count="2"`，各项的 `sheet` 为 Sheet1，`ref` 依次为 G1:I3 和 G6:I8。Excel 对象模型报告缓存各有 8 条记录，J19 为 143。清理作者、目录和 `refreshedBy` 后重开并保存，两份文件的 `cacheSource` 子树均与各自的输入逐字节相同。

### 边界输入读取与重存

每次只对一个原生样张副本修改下表所列内容。用 AppleScript 打开，读取记录数和总计，保存后比较缓存定义。四组读数均为 8 和 143，未主动刷新。

| 母本及合成输入 | 重存结果 |
| --- | --- |
| 自动分页，显式添加 `autoPage="1"` | 省略该属性 |
| 手工分页，第一块改为 `ref="$g$1:$i$3"` | 写回 `ref="G1:I3"` |
| 手工分页，移除 `pages`、两处 `page` 与 `rangeSets` 的计数 | 四处均补回 `count="2"` |
| 手工分页，定义工作簿名称 JanuarySales 指向 `Sheet1!$G$1:$I$3`，用该名称取代第一块的 `sheet` 和 `ref` | `cacheSource` 保持不变，第一块仍以名称表示 |

另用 openpyxl 3.1.3 的 `load_workbook` 分别打开两份原生样张，均因不接受 `count` 参数而抛出 `TypeError`，未取得另存件。

## 未实测范围

未实测 Windows、Web、Strict 原生写出、外部工作簿来源、空页字段、三至四个页字段、名称长度边界、页项引用失效或变更来源后刷新的结果。
