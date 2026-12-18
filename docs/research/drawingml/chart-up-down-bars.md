# 图表垂直线、高低点连线与涨跌柱

Excel for Mac 可以用空元素表示已启用的线条或柱。例如四系列股价图同时写出 `<c:upBars/>` 和 `<c:downBars/>`。对象模型能读出两种颜色，文件中这两个元素却都没有颜色声明。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.4–5、§21.2.2.96–97、§21.2.2.198 和附录 A.5.1 规定了各图表的子元素顺序。Part 4 的 Transitional `dml-chart.xsd` 在下列位置和基数上与 Strict 一致。

| 图表 | 在 `dLbls` 之后允许的线条和柱，按顺序列出 |
| --- | --- |
| 二维折线图 `lineChart`、股价图 `stockChart` | `dropLines`、`hiLowLines`、`upDownBars` |
| 三维折线图 `line3DChart`、二维和三维面积图 `areaChart`、`area3DChart` | `dropLines` |

这些元素均可省略且至多出现一次。垂直线 `dropLines` 和高低点连线 `hiLowLines` 使用 `CT_ChartLines`（§21.2.2.53、§21.2.2.80），只允许一个可选的 `spPr`。

涨跌柱 `upDownBars` 依次允许 `gapWidth`、`upBars`、`downBars`、`extLst`，各自可选且不重复。涨柱和跌柱各有一个可选的 `spPr`（§21.2.2.51、§21.2.2.217–218）。

§21.2.2.75 和 §21.2.3.16 将间距限定在 0% 至 500%。`gapWidth` 存在但省略 `val` 时，`CT_GapAmount` 的属性默认值是 `150%`。Strict 只允许带百分号的整数，Transitional 还接受此范围内的无符号整数。[MS-OI29500 §2.1.1475，2026-08-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-OI29500/%5bMS-OI29500%5d-260818.docx) 说明涨跌柱的间距按柱宽的百分比表示。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 操作[原生图表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)的独立副本。第二张图为两个系列的带标记折线图。开启垂直线、高低点连线和涨跌柱后，三个开关均返回真。未设置样式时，两个线条元素、涨柱和跌柱均为空元素，间距读数为 150，文件写出 `<c:gapWidth val="150"/>`。分别将间距设置为 0、72、500，读数和写出的裸整数都与设置值相同。

[股价图与折线图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-up-down-bars.xlsx)在同一张工作表中保留以下两种声明。

| 图表与操作 | 对象模型读数 | 图表 XML |
| --- | --- | --- |
| 首张图以 Sheet1!H1:L6 为源，按日期、开盘、最高、最低、收盘排列，改为四系列股价图 | 垂直线关闭，高低点连线和涨跌柱开启，间距 150。涨柱与跌柱填充色分别为 `F9F9F9`、`3F3F3F` | 省略 `dropLines`，`hiLowLines`、`upBars`、`downBars` 均为空元素，`gapWidth` 显式声明 150 |
| 第二张图开启三项，设置线条和跌柱颜色，间距改为 72 | 垂直线为 `305C9B`，高低点连线为 `75448C`，跌柱为 `B93F33`。涨柱颜色读数为 `missing value` | 两条线的颜色均在 `c:spPr/a:ln/a:solidFill` 下，跌柱颜色在 `c:spPr/a:solidFill` 下。涨柱为空元素，间距 72 |

另用独立副本对照图表类型。

- 将第二张图改为最高、最低、收盘三个系列的股价图。只有高低点连线开关为真，文件写出 `<c:hiLowLines/>`，未写出 `upDownBars`。
- 在四系列股价图中显式设置涨跌柱颜色为 `187A5E`、`B93F33`，读数和两侧的 `a:srgbClr` 一致。单独试设折线图涨柱颜色时，AppleScript 返回错误 −10006，该次操作未写入涨柱填充色。
- 分别改为三维折线图、二维面积图、三维面积图，打开垂直线并设置为 `305C9B`。三个副本均读到开关为真、颜色为 `305C9B`，XML 均写出同色的 `dropLines`。

### 边界输入读取与重存

将股价图与折线图样张脱敏后重新打开并保存。两张图的开关、间距和颜色读数保持不变。股价图的两个声明块与折线图的三个声明块（垂直线、高低点连线、涨跌柱中实际出现的元素）重存前后 XML 字节一致。

## 未实测范围

未实测其他平台或版本、Strict 原生写出、百分号写法及省略 `gapWidth@val` 的读取与重存、异常输入修复、最终渲染效果。
