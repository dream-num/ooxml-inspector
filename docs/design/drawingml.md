# `@ooxml-inspector/drawingml` 模块设计

`@ooxml-inspector/drawingml` 是供格式层（`@ooxml-inspector/xlsx` 及后续 `docx` / `pptx`）复用的内部共享包，按命名空间分别处理 **DrawingML Main（`a:`，§20.1）**、**DrawingML Chart（`c:`，§21.2）**、**图表样式与配色（`cs:`，MS-ODRAWXML §5.15）** 与 **ChartEx（`cx:`，MS-ODRAWXML §5.22）**。终端用户通过格式包或 `ooxml-inspector` 访问，不直接依赖本包。

- 整体架构与分层边界：[architecture.md](./architecture.md)
- 规范术语：[CONTEXT.md](../../CONTEXT.md)
- 规范调研与实测档案：`docs/research/drawingml/`

## 1. 职责与包边界

| 归属 `@ooxml-inspector/drawingml` | 留在对应格式包（如 `@ooxml-inspector/xlsx`） |
| --- | --- |
| 独立 DrawingML Part 解析：`parseThemePart()`（`a:theme`）、`parseChartPart()`（`c:chartSpace`）、`parseChartExPart()`（`cx:chartSpace`）、`parseChartStylePart()`（`cs:chartStyle`）、`parseChartColorStylePart()`（`cs:colorStyle`） | 各格式专属宿主与锚点：`xdr:wsDr`（Excel）、`wp:`（Word）、`p:`（PPT） |
| 宿主无关的 `a:` 子树流式读取器：`readDrawingColor`、`xfrm`、`spPr`、`blipFill`、`txBody` 等 | 格式专属映射与 Facade：Excel `StyleColor.theme` 0–11 映射、主题色计算 |
| 错误类型 `DrawingMlError`（`INVALID_THEME` / `INVALID_DRAWING` / `INVALID_CHART`） | 格式包按需重导出返回值涉及的纯数据类型与 `DrawingMlError` |

依赖方向严格单向：`@ooxml-inspector/drawingml` 仅依赖 `@ooxml-inspector/xml` 与 `@ooxml-inspector/opc`，不含任何 SpreadsheetML / WordprocessingML / PresentationML 业务概念。

## 2. 命名空间与 Strict / Transitional 兼容

- **DrawingML Main（`a:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/main`
  - Strict：`http://purl.oclc.org/ooxml/drawingml/main`
- **DrawingML Chart（`c:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/chart`
  - Strict：`http://purl.oclc.org/ooxml/drawingml/chart`
- **百分比词法（`ST_*Percentage`）**：
  - Transitional 接受 1/1000 百分点整数（如 `50000`）与带 `%` 字面量（如 `"50%"`）；
  - Strict 仅接受带 `%` 的 `s:ST_*Percentage` 字面量；
  - 内存中统一按十进制精确左移三位折算为千分之一百分点数值（`100000 === 100%`，如 `"12.3456%"` 无损保留为 `12345.6`）。

## 3. 已落地公开契约（面向格式包）

- 命名空间常量：`DRAWINGML_MAIN_NS`、`DRAWINGML_MAIN_STRICT_NS`、`DRAWINGML_CHART_NS`、`DRAWINGML_CHART_STRICT_NS` 与基础接口 `DrawingMlPartModel`、`DrawingMlError`（`DrawingMlErrorCode` / `DrawingMlErrorOptions`）、`UnknownDrawingExtension`、`DrawingExtension`。

### 3.1 颜色基元（`src/main/color.ts`）

- `DrawingColor`：`srgbClr`、`scrgbClr`、`hslClr`、`sysClr`、`schemeClr`、`prstClr` 6 种 `EG_ColorChoice` 忠实联合类型，各自携带 `transforms: readonly DrawingColorTransform[]`（覆盖全部 28 种 `EG_ColorTransform`）。
- `readDrawingColor(r, dmlNs, parentName, errorCode, partPath)` / `readDrawingColorElement(r, tag, dmlNs, errorCode, partPath)` / `isDrawingColorTag(tag, dmlNs)`。

### 3.2 主题 Part（`src/main/theme.ts`）

- `parseThemePart(part: Part): ThemePart`
- `ThemePart`（实现 `DrawingMlPartModel`，提供 `path`、`rawPart` 与懒解析缓存的 `xmlDocument()`）：
  - `name: string | undefined`
  - `themeElements: ThemeElements`（`clrScheme: ColorScheme`、`fontScheme: ThemeFontScheme`、`fmtScheme: ThemeFormatScheme`）
  - `extraClrSchemeLst: readonly ExtraColorScheme[]`
  - `custClrLst: readonly CustomColor[]`
  - `extLst: readonly DrawingExtension[]`（对应 `<a:extLst>` / `CT_OfficeArtExtensionList`，按 `dml-main.xsd` 要求 `<a:ext>` 必须声明 `uri` 属性，缺失时抛出 `INVALID_THEME`，显式空串 `uri=""` 按 `xsd:token` 合法保留为 `""`；未建模扩展保留可 `JSON.stringify` 的独立 `XmlNode`）
- 严格校验 `CT_OfficeStyleSheet`、`CT_BaseStyles`、`CT_ColorScheme`（12 色槽位顺序必填）、`CT_FontScheme`、`CT_FontCollection`（`latin`/`ea`/`cs` 必填与 `font*`）及 `CT_StyleMatrix`（4 类样式列表各至少 3 项）。

### 3.3 通用图形、图片与文本框读取器（`src/main/geometry.ts`、`shape-geometry.ts`、`shape-props.ts`、`text-body.ts`）

- 几何与变换：`DrawingCoordinate`、`DrawingPoint2D`、`DrawingSize2D`、`DrawingTransform2D`、`DrawingGroupTransform2D`、`DrawingRelativeRect` 及 `parseDrawingCoordinate` / `parsePositiveCoordinate` / `readDrawingPoint2D` / `readDrawingSize2D` / `readDrawingTransform2D` / `readDrawingGroupTransform2D` / `readDrawingRelativeRect`。
- 自定义几何：`DrawingCustomGeometry`、`DrawingGeomGuide`、`DrawingAdjustHandle`、`DrawingConnectionSite`、`DrawingAdjPoint2D`、`DrawingPath2D`、`DrawingPathCommand`。
- 非视觉属性与视觉属性：`DrawingNonVisualProps`、`DrawingFill`、`DrawingGradientStop`、`DrawingBlip`、`DrawingStretchInfo`、`DrawingTileInfo`、`DrawingBlipFill`、`DrawingLineProperties`、`DrawingPresetGeometry`、`DrawingShapeProperties`、`DrawingGroupShapeProperties` 及对应 `read*` 流式读取器。
- 文本框：`DrawingTextBody`、`DrawingTextBodyPr`、`DrawingTextParagraph`、`DrawingTextParagraphPr`、`DrawingTextRun`、`DrawingTextRunPr`、`readDrawingTextBody` 与纯文本提取函数 `drawingTextBodyToPlainText`。

`readDrawingShapeProperties` 读取绘图和图表的 `spPr`。`prstGeom` 与 `custGeom` 互斥，可以同时省略。预设形状名称沿用字符串，两个分支都保留调整值列表 `avLst`。可选列表省略时为 `undefined`，空列表为 `[]`。自定义几何必须声明 `pathLst`。每条路径的 `commands` 保留文件顺序，按 `type` 区分。移动和直线的 `pt` 为单点，二次和三次贝塞尔曲线的 `pt` 分别为二元组和三元组，终点排在最后。

可调整坐标和角度的联合类型允许导向值名称。范围内的整数读为数字，带单位的坐标、`3cd4` 等引用及超出整数范围的 token 保留为字符串。`path.w` 与 `path.h` 只接受范围内的非负整数。公式 `fmla` 保留 XML 属性文本，不解析引用或求值。见[形状几何与调整值](../research/drawingml/main/custom-geometry.md)。

`DrawingBlipFill.tile` 和 `stretch` 互斥。两者均可为 `undefined`，空的 `a:tile` 则保留为所有属性均为 `undefined` 的 `DrawingTileInfo`。解析器不补 Office 继承值。缩放按第 2 节的百分比规则读取，允许负值，保留换算后的小数部分，避免按 Excel 重存时的精度截断。见[平铺属性实测](../research/drawingml/main/tile.md)。

### 3.4 图表 Part（`src/chart/`）

- `parseChartPart(part: Part): ChartPart`
- `ChartPart`（实现 `DrawingMlPartModel`，提供 `path`、`rawPart` 与懒解析缓存的 `xmlDocument()`）：
  - 顶层属性：`date1904`、`lang`、`roundedCorners`、`style`（1–48）、`clrMapOvr`、`pivotSource`、`protection`、`chart`、`spPr`、`txPr`、`externalData`、`printSettings`、`userShapesRId`、`extLst: readonly DrawingExtension[]`（按 `dml-chart.xsd` `CT_Extension`，`uri` 可选；尽管 XSD 的 `<xsd:any processContents="lax"/>` 默认 `minOccurs="1"`，真实 Excel 会写出零子元素的自闭合 `<c:ext uri="..."/>`，因此刻意不对未知 `<c:ext>` 强校验子元素个数，仅在后续为特定 URI 强类型建模时校验其载荷结构）。
  - `chart: Chart`：`title`（`ChartTx` 支持 `strRef` 与 `rich` 复用 `DrawingTextBody`）、`autoTitleDeleted`、`view3D`、`plotArea`、`legend`、`plotVisOnly`、`dispBlanksAs`、`showDLblsOverMax`。
  - `plotArea: ChartPlotArea`：`layout`、`charts: readonly ChartPlot[]`（覆盖 ECMA-376 全部 16 种图表元素及组合图顺序）、`axes: readonly ChartAxis[]`（`catAx`/`valAx`/`dateAx`/`serAx`）、`dTable`、`spPr`。
  - 数据源与系列细节：`ChartNumDataSource`、`ChartAxDataSource`（含 `multiLvlStrRef`）、`ChartSerTx`、`ChartDataLabels`/`ChartDataLabel`、`ChartDataPoint`、`ChartMarker`、`ChartTrendline`、`ChartErrorBars`。
  - 严格区分 ChartML 整百分比词法（Strict 必须带 `%`，Transitional 接受裸整数或 `%`）与 Strict 禁止 `<c:legacyDrawingHF>` 的约束。

### 3.5 ChartEx Part（`src/chart-ex/`）

`parseChartExPart(part)` 流式读取 [`cx:chartSpace`](../research/drawingml/chart-ex.md)，返回 `ChartExPart`。它与普通图表共用数值、富文本、未知扩展和按需 XML Tree 读取器。两种图表有各自的数据组织方式，分别建模。

- `chartData.data` 按顺序保留数据声明，拒绝重复的声明 ID 和没有维度的 `data`。维度可以只有公式，也可以只含层级，或同时提供两者。每个层级保留声明的 `ptCount` 和实际点列，按实际点数分配空间。数值限于有限的 double。
- `chart` 与 `dashboard` 二选一。图表保留系列、标题、图例、轴与缩放声明。系列上的 `dataId`、`axisIds` 和公式都保留原始引用，不检查目标或计算数据。仪表板的 HTML 资源只作为文本读取。
- `ChartExSeries.axisIds` 按声明顺序保留 `ChartExAxisId`。每项的 `source` 区分[排列图中的 `val` 属性](../research/drawingml/chart-ex.md#排列图的坐标轴引用)和 XSD 的元素文本（`text`），`value` 为无符号整数。两处同时给出数值时拒绝，即使数值相等。
- 已建模节点的 `cx:extLst` 保留为 `DrawingExtension` 列表。布局参数、数据点样式、打印设置等未建模内容可查 `xmlDocument()`。结构和字段违规抛出 `DrawingMlError`（`INVALID_CHART`），XML 语法错误透出 `XmlError`。

### 3.6 图表配色 Part（`src/chart-color-style.ts`）

`parseChartColorStylePart(part)` 流式读取 [`cs:colorStyle`](../research/drawingml/chart-color-style.md)，返回 `ChartColorStylePart`。保留方法名 `meth` 原文和可选编号 `id`。`colors` 复用 `DrawingColor`，记录每种颜色自身的变换。`variations` 按顺序返回 `ChartColorStyleVariation`，空变体的 `transforms` 为空数组，不能跳过。读取器不展开变体或计算系列颜色。

颜色、变换与 `cs:extLst` 内的 `a:ext` 按 §5.15 引用的 DrawingML Main 命名空间读取。未知扩展保留为 `DrawingExtension`。结构和属性非法时报告 `INVALID_CHART`，XML 语法错误透出 `XmlError`。

### 3.7 图表样式 Part（`src/chart-style.ts`）

`parseChartStylePart(part)` 按 [`cs:chartStyle` 的元素顺序与基数](../research/drawingml/chart-style.md)读取 `ChartStylePart`。各样式条目直接用元素名访问。可选的 `dataLabelCallout` 与 `dataPointMarkerLayout` 省略时为 `undefined`。根和条目的扩展均保留为 `DrawingExtension`。

`ChartStyleEntry` 分开保存四个引用与显式格式。引用中的 `color` 和 `styleClr` 可同时存在。`styleClr.val` 保留字符串，避免把 `"001"` 归一成 `1`。`mods` 按 XML 空白分词，保留顺序和重复项。线宽倍率 `lineWidthScale` 省略时为 `undefined`，显式空元素为 `''`，非空文本沿用图表的有限双精度数校验。这样可以区分省略、空元素和显式数值 `1`。

`spPr`、`defRPr`、`bodyPr` 复用 DrawingML Main 的形状、文本片段和文本框属性模型，模型未覆盖的内容可经 `xmlDocument()` 核对。读取样式不解析主题与配色引用，也不计算最终格式。
