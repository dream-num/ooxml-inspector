# DrawingML Chart（`xl/charts/chart*.xml` / `c:chartSpace`）规范与 Excel 实测

- **规范依据**：ECMA-376 Part 1 §21.2（DrawingML - Charts，`dml-chart.xsd`）与 Part 4（Transitional）
- **实测软件**：Microsoft Excel for Mac `16.115.3`（构建 `16.115.26112915`）
- **实测样张**：
  - `packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx`（同表 4 个嵌入式图表：`barChart`、`lineChart`、`pieChart`、`scatterChart`）
  - `packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx`（嵌入式柱形图 `chart1.xml`）
  - `packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx`（独立图表工作表 `chartsheet` → `drawing1.xml` → `chart1.xml`）

## 1. 规范结构与 Strict / Transitional 差异

1. **命名空间**：
   - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/chart`（配合 `a:` `2006/main` 与 `r:` `2006/relationships`）；
   - Strict：`http://purl.oclc.org/ooxml/drawingml/chart`（配合 `a:` `drawingml/main` 与 `r:` `officeDocument/relationships`）。
2. **布尔值元素（`CT_Boolean`）**：
   - `val` 属性可选，XSD 默认值为 `true`（如 `<c:delete/>` 等价 `true`，`<c:delete val="0"/>` 为 `false`）。
3. **ChartML 整百分比类型差异**：
   - `ST_GapAmount`（0–500）、`ST_Overlap`（-100–100）、`ST_HPercent`（5–500）、`ST_DepthPercent`（20–2000）、`ST_BubbleScale`（0–300）、`ST_HoleSize`（1–90）、`ST_SecondPieSize`（5–200）、`ST_LblOffset`（0–1000）在 Transitional 中同时允许带 `%` 字符串与裸整数（以整百分点为单位，如 `150` 与 `"150%"` 均表示 150%）；
   - Strict 中仅允许带 `%` 的字符串字面量（如 `"150%"`），裸整数非法。
   - 这与 DrawingML Main `a:` 百分比（千分之一百分点，`100000 === 100%`）不同，需独立解析。
4. **Transitional 专有元素**：
   - `CT_PrintSettings` 末尾的 `<c:legacyDrawingHF r:id="..."/>` 仅存在于 Transitional `dml-chart.xsd`，Strict 中不存在。
5. **关系链路**：
   - 工作表 / 图表工作表 → `drawing` 关系 → `xl/drawings/drawing*.xml`（`<xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="..."/>`）→ `chart` 关系 → `xl/charts/chart*.xml`。

## 2. 真机 Excel 实测观察

在 Mac Excel `16.115.3` 中创建并保存 4 类图表（簇状柱形图、带标记折线图、饼图、XY 散点图）后解包核对 `xl/charts/chart1..4.xml`：

1. **`<c:style>` 被 `<mc:AlternateContent>` 包裹**：
   - Excel 不在 `<c:chartSpace>` 直接写 `<c:style val="2"/>`，而是输出：
     `<mc:AlternateContent><mc:Choice Requires="c14"><c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>`。
   - 遵循本仓库不对 MCE 做隐式改写的原则：直接子节点 `<c:style>` 解析到 `ChartPart.style`，被 `<mc:AlternateContent>` 包裹时保留 `style === undefined`，调用方可通过 `chartPart.xmlDocument()` 忠实检查 `mc:Choice` 与 `mc:Fallback`。
2. **图表标题与系列文本**：
   - 通过对象模型设置的静态标题写入 `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>...<a:r><a:t>...</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`，可直接复用 `a:CT_TextBody` 读取器与 `drawingTextBodyToPlainText`。
   - 系列名写入 `<c:ser><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>...</c:strCache></c:strRef></c:tx>`；分类写入 `<c:cat><c:strRef>`，数值写入 `<c:val><c:numRef>`（散点图为 `<c:xVal><c:numRef>` 与 `<c:yVal><c:numRef>`）。
3. **数据标签与扩展块**：
   - Excel 在 `<c:ser><c:dLbls>` 与图表级 `<c:dLbls>` 中同时写入 6 个 `show*` 开关，并在 `<c:ser>` / `<c:dLbls>` / `<c:chart>` 末尾附带 `c15:` / `c16:` / `c16r3:` 的 `<c:extLst>` 扩展（如 `c16:uniqueId`、`c16r3:dataDisplayOptions16`）。流式读取器安全跳过 `<c:extLst>` 与外域节点，原始扩展保留在 `xmlDocument()` 中。
4. **不同图表类型的坐标轴差异**：
   - `barChart`、`lineChart` 关联 1 个 `<c:catAx>` + 1 个 `<c:valAx>`；
   - `pieChart` 无坐标轴（`plotArea.axes` 为空数组）；
   - `scatterChart` 关联 2 个 `<c:valAx>`（底轴 `axPos="b"` 与左轴 `axPos="l"`），默认输出 `<c:scatterStyle val="lineMarker"/>` 并在系列 `<c:spPr><a:ln w="38100"><a:noFill/></a:ln></c:spPr>` 中隐藏连线。

## 3. 未实测范围

- Windows Excel / Excel for the Web 与 LibreOffice Calc 生成的 ChartML 差异（如 3D 图表 `bar3DChart`/`line3DChart`/`surfaceChart`、组合图、多级分类 `multiLvlStrRef`、日期轴 `dateAx`、误差线 `errBars`、趋势线 `trendline`）未在真机实测，相关类型与顺序校验依据 ECMA-376 4th Edition Strict/Transitional `dml-chart.xsd` 并在单测中覆盖。
- Excel 2016+ 扩展图表命名空间（`cx:chartSpace`，如瀑布图、树状图、箱线图、漏斗图）不属于 ECMA-376 `c:chartSpace` 标准图表，未建模，可通过 `rawPackage` 与 XML Tree 检查。
