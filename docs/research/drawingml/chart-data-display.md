# 图表是否将 #N/A 按空白显示

图表主体的 `dispNaAsBlank` 控制是否把 `#N/A` 当作空白，标准 `dispBlanksAs` 则决定如何显示空白。Excel for Mac 在本组样张中将前者的真值写成 1，重存假值时省略整个显示选项扩展。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.27、§21.2.2.64 及 Part 1、Part 4 的 `dml-chart.xsd` 中，Strict 与 Transitional 的 `CT_Chart` 均允许在末尾出现一次 `extLst`。它可以含零至多个 `ext`，每个条目的 `uri` 为可选的 `xsd:token`，载荷为一个 `xsd:any` 元素。

[MS-ODRAWXML 35.0 §2.33.1.1、§2.33.3.1](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-ODRAWXML/%5bMS-ODRAWXML%5d-261006.docx)、[§2.33.3.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/532c066f-fb03-42d5-9b4c-043a22279986) 和 [§5.31](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/07ad9d54-eb9e-4d52-831e-aa6487b295c2) 定义了 `http://schemas.microsoft.com/office/drawing/2017/03/chart` 下的 `dataDisplayOptions16`。它可含一个同命名空间的 `dispNaAsBlank`。该元素使用 `CT_BooleanFalse`，`val` 接受 `0`、`1`、`false`、`true`。元素存在而属性省略时默认值为假。该条款未规定整个元素缺失时的显示效果。

本次在 35.0 版正文和架构中未检索到下述扩展 URI。挂载位置、URI 和大小写重存结果均来自样张。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

[图表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx) 的柱形图、折线图、饼图和散点图都在 `c:chartSpace/c:chart/c:extLst/c:ext` 写出 `uri="{56B9EC1D-385E-4148-901F-78D8002777C0}"`。载荷为 `c16r3:dataDisplayOptions16`，子元素 `c16r3:dispNaAsBlank` 的 `val` 均为 1。

### 边界输入读取与重存

用上述样张制作两份合成输入，按图表顺序各改一处。通过 AppleScript 在 Excel 中打开副本、保存并关闭，再逐个对比图表 XML。

| 图表 | 第一份输入 | 第二份输入 | 第二份重存结果 |
| --- | --- | --- | --- |
| 柱形图 | `val="0"` | `val="true"` | `val="1"` |
| 折线图 | 保留元素，删除 `val` | `val="false"` | 扩展消失 |
| 饼图 | 只删除 `dispNaAsBlank` | URI 字母改为小写 | URI 恢复大写，值为 1 |
| 散点图 | 删除整个图表主体扩展列表 | 将前缀改为 `alt` | 值为 1 |

第一份重存后四张图都没有该扩展。省略 `val` 和显式假值的重存结果相同，与属性默认值一致。仅凭重存结果无法判断整个元素或扩展缺失时的显示效果。

此外，在 3 份原生 Microsoft Macintosh Excel `16.0300` 工作簿中观测到 `<c:chart>` 尾部按 `<c:dispBlanksAs>` → `<c:extLst>`（含 `{56B9EC1D-385E-4148-901F-78D8002777C0}` / `c16r3:dataDisplayOptions16`）→ `<c:showDLblsOverMax val="0"/>` 顺序写出（`<c:extLst>` 位于 `<c:showDLblsOverMax>` 之前）。经 Excel for Mac `16.115.3 (16.115.26112915)` 打开**无修复弹窗**；重存后同时保留 `<c:showDLblsOverMax val="0"/>` 与 `c16r3:dataDisplayOptions16`，并将 `<c:showDLblsOverMax>` 重排至 `<c:extLst>` 之前。

## 未实测范围

未读取该开关对应的对象模型属性，未实测含 `#N/A` 数据的显示效果、非法输入的重存、Strict 写出、Windows 或网页版。
