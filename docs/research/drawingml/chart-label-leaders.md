# 图表数据标签的引导线

Excel for Mac 在同一个柱形图系列上写出了 `c:showLeaderLines val="0"` 和 `c15:showLeaderLines val="1"`。引导线的宽度与颜色位于后者同级的 `c15:leaderLines` 中。饼图则会保留一个没有子元素的 `c:ext`。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.49、§21.2.2.62、§21.2.2.64 和 Part 1、Part 4 的 `dml-chart.xsd` 对 `c:dLbls` 的扩展列表约束一致。末尾可有一个 `c:extLst`，其中可有零到多个 `c:ext`。`uri` 是可选的 `xsd:token`。`CT_Extension` 中的 `xsd:any` 未指定出现次数，按 XSD 应有一个子元素。

[MS-ODRAWXML §2.2.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/80e97775-804a-4f7e-90a1-8e87e1734d83) 在数据标签集合下为七种子元素列出同一个 URI `{CE6537A1-D6FC-4f65-9D91-7224C49458BB}`。其中包括 `showLeaderLines`、`leaderLines` 和 `layout`。该表未说明多个子元素如何组合。[§5.13](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1c52d959-25d3-4556-9381-cc86c1221029) 的命名空间是 `http://schemas.microsoft.com/office/drawing/2012/chart`（`c15`）。

- `c15:showLeaderLines` 使用 `c:CT_Boolean`。可选属性 `val` 接受 `0`、`1`、`false`、`true`。元素存在而属性省略时默认为真（ECMA-376 Part 1 §21.2.2.183）。
- `c15:leaderLines` 使用 `c:CT_ChartLines`，可以为空，也可包含一个 `c:spPr`（§21.2.2.92、§21.2.2.197）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 在[图表母本](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)的独立副本上做四组实验。读取柱形图两个系列与饼图系列的 `has leader lines`，保存后解包核对各自的 `c:ser/c:dLbls`。

| 操作 | 对象模型读数（柱形图第一、第二系列，饼图） | 写出结果 |
| --- | --- | --- |
| 直接保存 | 开、开、开 | 柱形图两处标准开关均为 0，扩展开关均为 1。饼图标准开关为 1，扩展为空 |
| 关闭柱形图第一系列与饼图的引导线 | 关、开、关 | 柱形图第一系列只改变扩展开关。饼图系列和图表两级的标准开关均变为 0 |
| 仅将柱形图第二系列的引导线改为 2.25 磅、RGB(23, 75, 145) | 开、开、开 | 同一个 `c:ext` 中先写扩展开关，再写线条样式 |
| [同时设置开关和样式](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-label-leaders.xlsx) | 关、开、关 | 第二系列的标准开关仍为 0，扩展开关为 1，样式与单独设置时相同 |

线条样式位于 `c15:leaderLines/c:spPr/a:ln`，`w="28575"`，其下 `a:solidFill/a:srgbClr` 的 `val="174B91"`。上述含两个子元素的扩展和饼图系列的空扩展都与通用 XSD 的单子元素约束不同。

### 边界输入读取与重存

重开四组脱敏副本，开关读数与保存前一致。组合样张中第二系列的线宽仍为 2.25 磅，颜色为 RGB(23, 75, 145)。直接重存后 16 个图表 XML 逐字节一致。另在组合样张的副本中关闭第二系列的引导线，重存后该系列的扩展开关为 0，`c15:leaderLines` 消失。

用 openpyxl 3.1.3 打开组合样张并直接另存，柱形图两个系列的标准开关仍为 0，两处 `c:dLbls/c:extLst` 均消失。此项仅对比另存前后的 XML。

## 未实测范围

未实测 Windows、Web、Strict 原生输出、扩展开关省略 `val`、重复开关、未知子元素的重存和实际绘制效果。
