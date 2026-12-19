# DrawingML Chart（`xl/charts/chart*.xml` / `c:chartSpace`）

DrawingML 图表 Part（`c:chartSpace`）经由工作表或图表工作表的 `drawing` 关系与 `<xdr:graphicFrame>` 内的 `<c:chart r:id="..."/>` 间接挂载；其整百分比类型以整百分点编码（不同于 `a:` 的千分之一百分点），Strict 模式下禁用裸整数。本篇样张中，Excel for Mac 原生保存时会把 `<c:style>` 包裹在 `<mc:AlternateContent>` 中，并在系列、数据标签与图表节点末尾附加 `c15:`/`c16:`/`c16r3:` 扩展块。

## 规范

依据 ECMA-376 Part 1 §21.2（DrawingML - Charts，`dml-chart.xsd`）与 Part 4（Transitional）：

- **命名空间**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/chart`（配合 `a:` `2006/main` 与 `r:` `2006/relationships`）；
  - Strict：`http://purl.oclc.org/ooxml/drawingml/chart`（配合 `a:` `drawingml/main` 与 `r:` `officeDocument/relationships`）。
- **布尔值元素（`CT_Boolean`）**：`val` 属性可选，XSD 默认值为 `true`（如 `<c:delete/>` 等价于 `true`，`<c:delete val="0"/>` 为 `false`）。
- **ChartML 整百分比类型差异**：
  - `ST_GapAmount`（0–500）、`ST_Overlap`（-100–100）、`ST_HPercent`（5–500）、`ST_DepthPercent`（20–2000）、`ST_BubbleScale`（0–300）、`ST_HoleSize`（1–90）、`ST_SecondPieSize`（5–200）、`ST_LblOffset`（0–1000）在 Transitional 中同时允许带 `%` 字符串与裸整数（以整百分点为单位，如 `150` 与 `"150%"` 均表示 150%）；
  - Strict 中仅允许带 `%` 的字符串字面量（如 `"150%"`），裸整数非法；
  - 这与 DrawingML Main `a:` 百分比（千分之一百分点，`100000` 表示 100%）编码单位不同。
- **Transitional 专有元素**：`CT_PrintSettings` 末尾的 `<c:legacyDrawingHF r:id="..."/>` 仅存在于 Transitional `dml-chart.xsd`，Strict 中不存在。
- **关系链路**：工作表 / 图表工作表 → `drawing` 关系 → `xl/drawings/drawing*.xml`（`<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="..."/>`）→ `chart` 关系 → `xl/charts/chart*.xml`。
- **系列（ECMA-376 Part 1 §21.2.2.167–174、§A.5.1）**：Strict 与 Transitional 的 `dml-chart.xsd` 均以 `xsd:sequence` 定义系列子元素。`EG_SerShared` 开头的 `idx`、`order` 各必需一次。`CT_BarSer` 中 `invertIfNegative` 在 `dLbls`、`cat`、`val` 之前，`CT_LineSer` 中 `smooth` 在 `cat`、`val` 之后。这些可选元素各至多出现一次。
- **数据标签集合（`CT_DLbls`，ECMA-376 Part 1 §21.2.2.49）**：`dml-chart.xsd` 将 `<c:delete>` 与 `EG_DLblShared`（及后续 `<c:showLeaderLines>` / `<c:leaderLines>`）置于同一 `<xsd:choice>` 中互斥；在 `EG_DLblShared` 顺序内，`<c:dLblPos>` 须位于 `<c:txPr>` 之后、`<c:showLegendKey>`–`<c:showBubbleSize>` 之前。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

核对 3 份原生样张中的 `xl/charts/chart*.xml`：[四类嵌入式图表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)（同表 4 个嵌入式图表 `chart1..4.xml`：簇状柱形图 `barChart`、带标记折线图 `lineChart`、饼图 `pieChart`、XY 散点图 `scatterChart`）、[工作表绘图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)（嵌入式柱形图 `chart1.xml`）与[工作表与图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)（独立图表工作表 `chartsheet` → `drawing1.xml` → `chart1.xml`）：

- **`<c:style>` 被 `<mc:AlternateContent>` 包裹**：本组原生样张未在 `<c:chartSpace>` 直接写出 `<c:style val="2"/>`，而是输出：
  ```xml
  <mc:AlternateContent><mc:Choice Requires="c14"><c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>
  ```
- **图表标题与系列文本**：
  - 通过对象模型设置的静态标题写入 `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>...<a:r><a:t>...</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`，其中 `<c:rich>` 遵循 `a:CT_TextBody` 结构；
  - 系列名写入 `<c:ser><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>...</c:strCache></c:strRef></c:tx>`；分类写入 `<c:cat><c:strRef>`，数值写入 `<c:val><c:numRef>`（散点图为 `<c:xVal><c:numRef>` 与 `<c:yVal><c:numRef>`）。
- **数据标签与扩展块**：Excel 在 `<c:ser><c:dLbls>` 与图表级 `<c:dLbls>` 中同时写出 6 个 `show*` 开关，并在 `<c:ser>`、`<c:dLbls>`、`<c:chart>` 末尾附带 `c15:`、`c16:`、`c16r3:` 的 `<c:extLst>` 扩展（如 `c16:uniqueId`、`c16r3:dataDisplayOptions16`）。
- **不同图表类型的坐标轴差异**：
  - `barChart`、`lineChart` 关联 1 个 `<c:catAx>` 与 1 个 `<c:valAx>`；
  - `pieChart` 无坐标轴（`<c:plotArea>` 不含坐标轴元素）；
  - `scatterChart` 关联 2 个 `<c:valAx>`（底轴 `axPos="b"` 与左轴 `axPos="l"`），默认输出 `<c:scatterStyle val="lineMarker"/>`，并在系列 `<c:spPr><a:ln w="38100"><a:noFill/></a:ln></c:spPr>` 中隐藏连线。

- [股价图与折线图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-up-down-bars.xlsx)中的四系列股价图使用一条日期轴（`dateAx`）和一条数值轴（`valAx`）。折线图、面积图与股价图的线条和涨跌柱见[专项实测](./chart-up-down-bars.md)。
- 曲面图的色带索引、填充和空集合见[曲面图色带格式](./chart-surface-bands.md)。

### 有符号负整数坐标轴标识实测（Excel / PowerPoint for Mac `16.115.3 (16.115.26112915)`）

- 在 6 份原生 Microsoft Office PowerPoint `16.0000` 演示文稿中观测到图表 `<c:axId>` 与 `<c:crossAx>` 写出有符号 32 位负整数（如 `-2131847080`、`-2132247848`、`-2068027336`、`-2101159928`），偏离 `dml-chart.xsd` 的 `xsd:unsignedInt` 声明。
- 真机重存验证：PowerPoint for Mac `16.115.3` 打开含 `-2131847080` / `-2132247848` 的原生演示文稿**无修复弹窗**，重存后全部负整数 `<c:axId>` / `<c:crossAx>` 原样保留；Excel for Mac `16.115.3` 单变量探测将干净图表中的正轴 ID 替换为 `-2131847080` / `-2132247848` 同样**无修复弹窗打开**，重存后全部负值原样保留。

### 边界输入读取与重存

以下基于未入库第三方 `.xlsx` 样本与最小单变量探测在同版本 Excel for Mac 中验证：

- **`<c:dLbls>` 混用 `<c:delete>` 与 `EG_DLblShared`**：未入库第三方 `.xlsx` 图表样本中常见 `<c:delete val="0"/>` 与 `<c:txPr>`、`<c:dLblPos>`、`<c:show*>` 同存；实测 `<c:delete val="0"/>` 与单变量变体 `<c:delete val="1"/>` 均**无修复弹窗打开**。重存后 `delete="0"` 场景保留标签样式与开关并省略 `<c:delete>`；`delete="1"` 场景清空可见开关（如 `showPercent="0"`）并省略 `<c:delete>`、`<c:txPr>` 与 `<c:dLblPos>`。
- **`<c:dLbls>` 中 `<c:dLblPos>` 乱序**：未入库第三方股价图样本中 `<c:dLblPos val="bestFit"/>` 出现在 `<c:showBubbleSize>` 之后，Excel **无修复弹窗打开**（重存时丢弃该错位 `<c:dLblPos>`）。

### 系列子元素顺序

以 [charts.xlsx](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx) 的独立副本为输入，每次仅移动首个 `<c:ser>` 中的一个元素。两例均无修复弹窗打开。核对留存的重存前后文件，两个目标图表 Part 重存后均与原生母本逐字节相同，分类、数值及其缓存均保留。

| 目标 | 移动后的局部顺序 | Excel 重存后的局部顺序 |
| --- | --- | --- |
| `xl/charts/chart1.xml` 柱形图 | `dLbls → cat → val → invertIfNegative(val="0") → extLst` | `invertIfNegative(val="0") → dLbls → cat → val → extLst` |
| `xl/charts/chart2.xml` 折线图 | `smooth(val="0") → cat → val → extLst` | `cat → val → smooth(val="0") → extLst` |

## 未实测范围

- Excel for Mac 16.115.3（16.115.26112915）复测时仍占用一份先前的临时文件。上述两例和在柱形图首个系列中紧邻重复 `<c:invertIfNegative val="0"/>` 的对照均等待打开超时。上表依据此前的往返文件，两份输入的各 Part 均与复测输入相同。重复声明是否触发修复及重存结果未确认。其他系列类型和顺序组合未实测。

- Windows Excel、Excel for the Web 与 LibreOffice Calc 生成的 ChartML 差异，以及 Strict 写出均未实测。样式分支的重存结果见[图表样式](./chart-styles.md)。
- 三维柱形图和三维面积图的底面、墙面、系列与点的图片选项见[专项实测](./chart-surfaces.md)。
- 组合图、多级分类（`multiLvlStrRef`）、日期轴的刻度与单位设置、误差线（`errBars`）与趋势线（`trendline`）未在 Excel 实测（相关元素类型与顺序约束依据 ECMA-376 4th Edition Strict/Transitional `dml-chart.xsd`）。
- 扩展图表使用独立的 `cx:chartSpace`。瀑布图与直方图的实测见 [ChartEx](./chart-ex.md)。
