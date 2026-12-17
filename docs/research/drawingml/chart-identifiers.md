# 图表系列、数据点与单个数据标签的标识

Excel for Mac 会在系列、单个数据点和单个数据标签各自的扩展列表中写入 `c16:uniqueId`。本次饼图样张中，第一个扇区与对应标签共享一个值。删除散点图的系列标识后重存，文件中出现了新标识。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.47、§21.2.2.52、§21.2.2.64、§21.2.2.167–174 和 Part 1、Part 4 的 `dml-chart.xsd` 中，八种系列结构以及 `dPt`、`dLbl` 都允许末尾出现一个 `extLst`。列表可以有零到多个 `ext`，每项的 `uri` 可省略。Strict 与 Transitional 的这些约束一致。

[MS-ODRAWXML 35.0](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-ODRAWXML/%5bMS-ODRAWXML%5d-261006.docx) §2.22.3.6 和 §5.20 在 `http://schemas.microsoft.com/office/drawing/2014/chart` 中定义了 `CT_ChartUniqueID`。正文称其 `val` 为数据点的 GUID，架构要求该属性为必填字符串，未指定正则模式。该类型用于筛选类别例外和数据点标识映射。本次在该版中未检索到下述扩展 URI，三个挂载位置及其载荷形态取自样张。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

[原始工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx) 的四张图表共有六个系列。用 AppleScript 在副本中将饼图第一个扇区的 `explosion` 设为 25，给前两个扇区启用数据标签并设置文本 `First` 和 `Next`。保存为[标识样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-identifiers.xlsx)。脱敏后重新打开，对象模型仍读到 25、`First` 和 `Next`。

六个系列、一个数据点和两个标签都在各自的 `c:extLst` 中写有 `<c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}">`，直接子元素为 `c16:uniqueId`。重存后九个值不变。饼图中的四个值如下。

| 所属元素 | idx | uniqueId 的 val |
| --- | ---: | --- |
| 系列 `ser` | 0 | `{00000004-64B3-ED41-8B0D-3648044EE592}` |
| 扇区 `dPt` | 0 | `{00000000-4561-1A4E-A0C3-EBEE3E8DE59C}` |
| 标签 `dLbl` | 0 | `{00000000-4561-1A4E-A0C3-EBEE3E8DE59C}` |
| 标签 `dLbl` | 1 | `{00000001-4561-1A4E-A0C3-EBEE3E8DE59C}` |

两个标签的标识扩展之前各有一条 `c15:showDataLabelsRange` 扩展，值为 0。

### 边界输入读取与重存

以标识样张为母本制作合成输入，每张图各改一处。通过 Excel 打开副本，读到的扇区分离度及标签文本不变。保存后对照四个图表文件。

| 图表 | 输入 | 重存结果 |
| --- | --- | --- |
| 柱形图 | 第一个系列标识扩展的 URI 改为小写 | URI 恢复大写，标识值不变 |
| 折线图 | 第一个系列标识的 `val` 改为小写 | 字母恢复大写 |
| 饼图 | `c16` 前缀改为 `alt`，命名空间不变 | 四个标识值不变 |
| 散点图 | 删除系列中只含标识的扩展列表 | 生成与原值不同的系列标识 |

## 未实测范围

未实测 Windows、网页版、原生 Strict、非 GUID 字符串的 Excel 读取与重存、系列排序或筛选后的标识变化。样张中相同的标识值不能证明数据点与标签总是一一对应。
