# 透视缓存计算项

Excel 在 Region 字段新增计算项后，缓存定义的 `calculatedItem` 省略了 `field`。公式写在该元素上，作用区域中的 `reference` 另有自己的 `field`。两处声明可以同时出现。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.67、§18.10.1.8–9 及 Part 1、Part 4 的 SpreadsheetML Schema 对计算项有以下规定。

- `pivotCacheDefinition` 在 `tupleCache` 之后、`calculatedMembers` 之前允许一个 `calculatedItems`。该列表至少有一项，`count` 为可选无符号整数。
- 每个 `calculatedItem` 必须有一个 [`pivotArea`](pivot-formats.md#规范)，后面可接一个 `extLst`。`field` 为可选无符号整数，`formula` 为可选的 `ST_Xstring`（§22.9.2.19）。
- 计算项适用于工作表或非 OLAP 外部来源。公式可以带字段名限定项名，不能引用单元格、定义名称或总计。OLAP 计算成员另见 §18.10.1.10。

§18.10.1.8 将 `field` 描述为 `pivotField` 索引。[MS-OI29500，2026-08-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-OI29500/%5bMS-OI29500%5d-260818.docx) §2.1.744 则将其解释为 `cacheField` 索引，要求小于缓存字段数。该条款还说明 `pivotArea` 指定公式适用的单元格，`formula` 遵循 §18.17 的计算项公式语法。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[报表筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-page.xlsx)的副本中，用 VBA 清除 Sales 表第一张透视表的筛选。对 Region 字段依次调用 [CalculatedItems.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.calculateditems.add)，每次添加后保存一份副本。重新打开脱敏后的文件，读取计算项个数及 A9:B15，重存后对比缓存定义。

| 新增项 | VBA 公式 | 写出的 `formula` | `reference/x` 的 `v` | 新增项的值 | 总计 |
| --- | --- | --- | --- | --- | --- |
| Coast | `=East+West` | `Region[East]+Region[West]` | 3 | 22 | 48 |
| Gap | `=West-East` | `Region[West]-Region[East]` | 4 | 2 | 50 |

两份副本的计算项数分别为 1 和 2。每份重存前后的 `calculatedItems` 子树字节一致。[双计算项样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-calculated-items.xlsx)中，Region 的共享项索引 3 和 4 分别是 Coast 和 Gap，均带 `f="1"`。两个区域都写出 `cacheIndex="1" outline="0" fieldPosition="0"`，各含一条 `field="0" count="1"` 的引用。

### 边界输入读取与重存

从只有 Coast 的副本出发，每次只改一处。三次打开都读到一个计算项，Coast 为 22，总计为 48。

| 修改 | 重存结果 |
| --- | --- |
| 为 `calculatedItem` 添加 `field="0"` | 保留该属性，区域引用仍有自己的 `field="0"` |
| 删除 `calculatedItems` 的 `count` | 写回 `count="1"` |
| 将 `formula` 改为 `East+West` | 写回 `Region[East]+Region[West]` |

## openpyxl 3.1.3 重存

用 `load_workbook` 分别打开两份脱敏副本后直接另存。两份输出都保留公式和 `x` 的索引，在 `pivotArea` 上补写 `type="normal" dataOnly="1"`，省略 `reference` 的 `count`。未用 Excel 重开这两份输出。

## 未实测范围

未实测 Windows、网页版、原生 Strict、外部来源、修改数据后刷新及字段顺序不同时的索引解释。上述单元格读数来自打开文件时的报表。
