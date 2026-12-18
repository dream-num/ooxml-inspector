# 数值轴显示单位标签（`c:dispUnitsLbl`）

Mac Excel 的数值轴使用千为单位时，显示默认标签会写出空的 `c:dispUnitsLbl`，隐藏标签则省略该元素。单独设置标签格式时，即使没有 `c:tx`，也可以有边框和文字属性。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.23、§21.2.2.36、§21.2.2.45–46、§21.2.2.214 以及 Part 1 和 Part 4 的 `dml-chart.xsd` 给出以下约束。图表与 DrawingML 主命名空间见[图表](./chart.md)。

- 数值轴的 `c:dispUnits` 可省略。存在时先在 `c:builtInUnit` 与 `c:custUnit` 中选一个，随后可依次声明 `c:dispUnitsLbl` 和 `c:extLst`，各至多一次。
- Strict 和 Transitional 的 `CT_DispUnitsLbl` 均允许空元素。它的子元素依次为布局 `c:layout`、文本 `c:tx`、形状属性 `c:spPr` 和文字属性 `c:txPr`。四项均可省略，各至多一次。
- `c:tx` 采用 `CT_Tx`，须在字符串引用 `c:strRef` 与富文本 `c:rich` 中选一个。`c:rich` 和 `c:txPr` 的类型均为 `a:CT_TextBody`。

[MS-OI29500 §2.1.1442](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/cce3b3b3-a43d-4e95-b977-1428b377e670) 与 [§2.1.1448](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c9de0cf2-f9d5-416a-abe6-f1b160b4e823) 明确说明，标签存在但未声明 `c:tx` 时，Office 根据内置或自定义显示单位确定文字。下面的样张符合这一规则。条款没有指定各语言环境的具体字符串。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

通过 AppleScript 在[四图工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)的七份副本中分别设置柱形图数值轴的显示单位和标签。读取 `has display unit label` 及可见标签的 `caption`，保存后检查 `xl/charts/chart1.xml`。除自定义 2500 外，均设置 `builtInUnit` 为 `thousands`。

| 操作 | 对象模型读数 | `dispUnitsLbl` 的写出 |
| --- | --- | --- |
| 隐藏标签 | 假 | 省略 |
| 显示默认标签 | 真，千 | 空元素 |
| 自定义单位 2500 并显示标签 | 真，x 2500 | 空元素，前面是 `<c:custUnit val="2500"/>` |
| 指定文字 | 真，Sales (k) | `tx` 含富文本 |
| 指定文字、字号、粗体和位置 | 真，Sales (k) | `layout`、`tx` |
| 给默认标签设置字号、粗体和边框 | 真，千 | `spPr`、`txPr` |
| 指定文字、字号、粗体、位置和边框 | 真，Sales (k) | `layout`、`tx`、`spPr` |

在[组合样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-display-units.xlsx)中，柱形图使用最后一组设置，折线图给默认标签设置格式。两者均设为 14 磅粗体，边框为 2.25 磅、RGB `174B91`。边框写入 `spPr/a:ln`，`w="28575"`。字号和粗体分别写在柱形图 `tx/c:rich` 与折线图 `txPr` 下的 `a:p/a:pPr/a:defRPr` 中。散点图横轴使用千为单位并隐藏标签，纵轴使用自定义单位 2500 并显示默认标签。

### 边界输入读取与重存

七份单项样张和组合样张脱敏后分别重开并保存。按图表和轴位置对照，11 处 `c:dispUnits` 片段均与各自重存前逐字节一致。用 openpyxl 3.1.3 另存组合样张后，四处的单位值、标签有无和标签直接子元素顺序均保持不变。

## 未实测范围

Windows 版 Excel、Excel 网页版、Strict 原生写出、其他语言环境的默认文字、通过单元格引用提供单位标签及标签实际绘制位置均未实测。
