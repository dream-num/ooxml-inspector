# 演示文稿中的图表关系

普通图表和扩展图表各有自己的关系表。在构造的普通图表中，PowerPoint for Mac 重存时只保留了使用 `2012` 的那组关系。

## 规范

[MS-ODRAWXML §2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f9aca266-091b-4e55-823d-6db959a55010)、[§2.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d19093d2-c15c-42da-9a5d-9f6642fa9f31) 规定的[配色](../drawingml/chart-color-style.md#规范)和[样式](../drawingml/chart-style.md#规范)关系地址分别是 `http://schemas.microsoft.com/office/2012/relationships/chartColorStyle` 和 `http://schemas.microsoft.com/office/2012/relationships/chartStyle`。Mac Excel 原生文件还使用同路径的 `2011` 变体。两种关系各自指向独立的 XML 部件。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 边界输入读取与重存

在[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)的副本中，将第一页图形框改为普通饼图，移除原图示及对应关系。图表仅有一个值为 1 的数据点，嵌入[瀑布图工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx)，另取该工作簿的 `xl/charts/style1.xml`、`colors1.xml` 放入 `ppt/charts/`。在 `ppt/charts/_rels/chart1.xml.rels` 为它们添加内部关系，分别使用下表两套地址，其他内容相同。

| 样式与配色关系地址中的年份 | 打开 | 重存后图表关系表 |
| --- | --- | --- |
| `2011` | 无修复提示 | 仅剩嵌入工作簿关系 |
| `2012` | 无修复提示 | 两种关系均保留，仍使用 `2012`，样式关系 ID 变化 |

## 未实测范围

未实测 Strict、其他平台、扩展图表重存、两套地址同时出现或样式的显示效果。
