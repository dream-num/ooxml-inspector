# 透视图的系列格式与数据点格式

Excel for Mac 在同一张透视图中分别记录系列格式和数据点格式。第二个数据点的格式索引为 1，嵌套的数据标签索引仍为 0。即使没有手动设置系列填充色，图表也可以包含一条系列格式。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.27、§21.2.2.84、§21.2.2.142–144、§A.5.1 与 Part 4 的 `dml-chart.xsd` 对应结构如下。Strict 和 Transitional 在这些元素的顺序、基数和索引类型上一致。

- `c:chart` 可在 `c:autoTitleDeleted` 之后、`c:view3D` 之前包含一个 `c:pivotFmts`。容器允许零至多个 `c:pivotFmt`。
- 每个 `c:pivotFmt` 先写一个 `c:idx`，必填的 `val` 为无符号 32 位整数。随后可依次写 `c:spPr`、`c:txPr`、`c:marker`、`c:dLbl`、`c:extLst`，各至多一次。`c:dLbl` 内另有自己的 `c:idx`。
- §21.2.2.70 将 `c:pivotSource/c:fmtId` 对应到透视表定义的 `chartFormat@chart`，将 `chartFormat@format` 作为图表中 `pivotFmts` 的索引。§18.10.1.12 对后一个属性的说明却指向样式表的差量格式。

### Office 补充说明

[MS-OI29500，2026-08-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-OI29500/%5bMS-OI29500%5d-260818.docx) 有以下补充。

- §2.1.746 与 ECMA §21.2.2.70 一致，`format` 指向图表的 `pivotFmt`。ECMA §21.2.2.143 将集合描述为曲面图的分带格式，§2.1.1521 则明确它用于透视图，与 ECMA §21.2.2.142 对单个格式项的说明一致。
- §2.1.1482 要求同一集合中各 `idx` 的值唯一且不超过 2147483647。§2.1.1520 不允许 `txPr` 作为 `pivotFmt` 的直接子元素。这一限制不涉及 `dLbl` 内的 `txPr`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 在[透视缓存样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)的三个独立副本中，以 Sales 表的 A9:B13 为源创建簇状柱形图。每张图有一个系列、三个数据点。`pivotSource` 指向 Sales 的数据透视表，`fmtId` 为 0。

| 操作 | 对象模型读出的系列和第二点 RGB | 图表中按顺序写出的格式 |
| --- | --- | --- |
| 只插入图表 | 两者都是 `156082` | 一项，索引 0，无 `spPr` |
| 单独设置第二点的填充色并显示标签 | `156082`、`CE4E21` | 索引 0 仍无 `spPr`，索引 1 的填充色为 `CE4E21` |
| 先设置系列填充色，再设置第二点的填充色并显示标签 | `2B7E58`、`CE4E21` | 索引 0、1 的填充色依次为 `2B7E58`、`CE4E21` |

在[第三份样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/pivot-chart-formats.xlsx)中，透视表声明两个 `chartFormat`，`chart` 均为 0。`format="0"` 的条目写有 `series="1"`，`format="1"` 的条目省略 `series`，作用区域额外引用字段 0 的项 1。

图表内第一项格式的标记符号为 `none`，标签写出 `idx=0`、`delete=1`。第二项没有标记，标签写出 `idx=0`、`showVal=1` 和 `txPr`。两项格式都没有直接子元素 `txPr`。清除作者信息和绝对路径后重新打开并重存，两处颜色和第二点的标签开关保持不变，`pivotFmts` 的 XML 字节一致。

## 未实测范围

未实测 Windows、网页版、Strict 原生输出、OLAP、刷新后的格式映射、空列表，以及 Office 对重复或超出其上限的索引、格式项直接包含 `txPr` 时的读取和重存行为。
