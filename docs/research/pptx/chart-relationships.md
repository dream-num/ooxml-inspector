# 演示文稿中的图表关系

普通图表和扩展图表各有自己的关系表。在构造的普通图表中，PowerPoint for Mac 重存时只保留了使用 `2012` 的那组关系。

## 规范

[MS-ODRAWXML §2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f9aca266-091b-4e55-823d-6db959a55010)、[§2.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d19093d2-c15c-42da-9a5d-9f6642fa9f31) 规定的[配色](../drawingml/chart-color-style.md#规范)和[样式](../drawingml/chart-style.md#规范)关系地址分别是 `http://schemas.microsoft.com/office/2012/relationships/chartColorStyle` 和 `http://schemas.microsoft.com/office/2012/relationships/chartStyle`。Mac Excel 原生文件还使用同路径的 `2011` 变体。两种关系各自指向独立的 XML 部件。

[ECMA-376 第四版 Part 1 §21.2.2.63](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 和 [MS-ODRAWXML §2.24.3.29](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/9a9d715b-dcae-4b03-89e9-a6362994e1a2) 规定普通图表与扩展图表的 `externalData` 通过 `r:id` 引用图表自身的 `package` 或 `oleObject` 关系。普通图表的 `c:externalData` 位于 `c:chartSpace` 下，扩展图表的 `cx:externalData` 位于 [`cx:chartData`](../drawingml/chart-ex.md) 下。图表数据可以来自内嵌工作簿或外部链接。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 边界输入读取与重存

在[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)的副本中，将第一页图形框改为普通饼图，移除原图示及对应关系。图表仅有一个值为 1 的数据点，嵌入[瀑布图工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)，另取该工作簿的 `xl/charts/style1.xml`、`colors1.xml` 放入 `ppt/charts/`。在 `ppt/charts/_rels/chart1.xml.rels` 为它们添加内部关系，分别使用下表两套地址，其他内容相同。

| 样式与配色关系地址中的年份 | 打开 | 重存后图表关系表 |
| --- | --- | --- |
| `2011` | 无修复提示 | 仅剩嵌入工作簿关系 |
| `2012` | 无修复提示 | 两种关系均保留，仍使用 `2012`，样式关系 ID 变化 |

### 嵌入工作簿关系

使用上表 `2012` 组的原始副本，图表中的 `c:externalData` 通过 `rId3` 指向内嵌的[工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)，子元素 `c:autoUpdate` 为 `val="0"`。另取同一副本仅删除 `c:externalData` 及其子树，保留关系表和工作簿。

两份文件均无修复提示。前者重存后引用改为 `rId1`，工作簿改名，`autoUpdate` 仍为 `0`。后者重存后没有 `externalData`，图表关系表中的 `package` 和对应工作簿均消失。

## 未实测范围

未实测 Strict、其他平台、外部链接、`oleObject` 数据源、扩展图表重存、两套地址同时出现或样式的显示效果。
