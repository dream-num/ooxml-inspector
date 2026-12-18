# `@ooxml-inspector/drawingml` 模块设计

`@ooxml-inspector/drawingml` 是供格式层（`@ooxml-inspector/xlsx` 及后续 `docx` / `pptx`）复用的内部共享包，严格按 ECMA-376 命名空间承接 **DrawingML Main（`a:`，§20.1）** 与 **DrawingML Chart（`c:`，§21.2）** 的流式忠实解析。终端用户通过格式包或 `ooxml-inspector` 访问，不直接依赖本包。

- 整体架构与分层边界：[architecture.md](./architecture.md)
- 规范术语：[CONTEXT.md](../../CONTEXT.md)
- 规范调研与实测档案：`docs/research/drawingml/`

## 1. 职责与包边界

| 归属 `@ooxml-inspector/drawingml` | 留在对应格式包（如 `@ooxml-inspector/xlsx`） |
| --- | --- |
| 独立 DrawingML Part 解析：`parseThemePart()`（`a:theme`）、`parseChartPart()`（`c:chartSpace`） | 各格式专属宿主与锚点：`xdr:wsDr`（Excel）、`wp:`（Word）、`p:`（PPT） |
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
  - 顶层属性：`date1904`、`lang`、`roundedCorners`、`style`、`styleAlternatives`、`clrMapOvr`、`pivotSource`、`protection`、`chart`、`spPr`、`txPr`、`externalData`、`printSettings`、`userShapesRId`、`extLst: readonly DrawingExtension[]`（按 `dml-chart.xsd` `CT_Extension`，`uri` 可选；尽管 XSD 的 `<xsd:any processContents="lax"/>` 默认 `minOccurs="1"`，真实 Excel 会写出零子元素的自闭合 `<c:ext uri="..."/>`，因此刻意不对未知 `<c:ext>` 强校验子元素个数，仅在后续为特定 URI 强类型建模时校验其载荷结构）。
  - [图表样式](../research/drawingml/chart-styles.md)占一个位置。直接声明读入 `style`（1–48）。含已建模样式的 `mc:AlternateContent` 读入 `styleAlternatives: ChartStyleAlternatives | undefined`，此时 `style` 仍为 `undefined`。两种写法在 Excel 中可以读到相同编号，但重存后仍有区别。
    - `choices` 按文档顺序保留 `requires` 原文及各分支直接声明的 `style` 或 `c14Style`（101–148）。未知内容不占用样式字段，原文可查 `xmlDocument()`。`requiresNamespaces` 按 `Choice` 处的前缀绑定列出 URI，顺序与 `requires` 中的前缀一致，重复项保留。省略回退分支时 `fallback` 为 `undefined`，空回退分支则保留对象。
    - 扩展编号必须比同组 `fallback.style` 大 100。违反这项局部约束、编号越界、前缀未绑定、分支顺序或样式位置错误时抛出 `INVALID_CHART`。读取器不选择生效分支，也不展开嵌套的备选内容。
  - `chart: Chart`：`title`（`ChartTx` 支持 `strRef` 与 `rich` 复用 `DrawingTextBody`）、`autoTitleDeleted`、`view3D`、`plotArea`、`legend`、`plotVisOnly`、`dispBlanksAs`、`showDLblsOverMax`、`extLst: readonly ChartExtension[]`。
    - `ChartPart.chart.extLst` 只读图表主体扩展，与根上的 `ChartPart.extLst` 分开。按[样张中的 URI](../research/drawingml/chart-data-display.md) 忽略大小写识别 `dataDisplayOptions16`，保留 URI 大小写和条目顺序。已知载荷结构或布尔词法非法时抛出 `INVALID_CHART`。其他条目（含未写 URI 的条目）保留为 `UnknownDrawingExtension`。
    - 缺少 `dispNaAsBlank` 元素时该字段为 `undefined`。元素存在但省略 `val` 时读为 `false`，依据是 `CT_BooleanFalse` 的默认值和 Excel 重存结果。可通过 `xmlDocument()` 检查原始写法。该开关与 `dispBlanksAs` 分别读取，不推算图表显示效果。
  - `plotArea: ChartPlotArea`：`layout`、`charts: readonly ChartPlot[]`（覆盖 ECMA-376 全部 16 种图表元素及组合图顺序）、`axes: readonly ChartAxis[]`（`catAx`/`valAx`/`dateAx`/`serAx`）、`dTable`、`spPr`。
  - 数据源与系列细节：`ChartNumDataSource`、`ChartAxDataSource`（含 `multiLvlStrRef`）、`ChartSerTx`、`ChartDataLabels`/`ChartDataLabel`、`ChartDataPoint`、`ChartMarker`、`ChartTrendline`、`ChartErrorBars`。
  - `ChartSeriesBase`、`ChartDataPoint` 与 `ChartDataLabel` 的 `extLst` 各自按顺序返回 `readonly ChartSeriesExtension[]`。按[实测 URI](../research/drawingml/chart-identifiers.md) 忽略大小写识别 `uniqueId`，保留 URI 大小写和 `val` 字符串。已知条目应当有且只有一个 `c16:uniqueId` 子元素，且必须声明 `val`，否则抛出 `INVALID_CHART`。其他条目（含省略 URI 的条目）保留原始节点。
    - `CT_ChartUniqueID` 的 `val` 使用字符串类型。上述挂载位置依据样张识别，不另加 GUID 格式限制。缺少标识时不生成新值，不要求不同对象的标识互异，也不依据标识关联数据点和标签。
  - `ChartDataLabels.extLst` 只描述标签集合，与单个标签的扩展分开。按 URI 忽略大小写识别 `dataLabels`，其余条目保留原始节点。[Excel 会写出空扩展，也会把开关和样式放进同一条扩展](../research/drawingml/chart-label-leaders.md)，因此 `children` 按顺序保留所有子元素，允许空数组。仅展开 `c15:showLeaderLines` 和 `c15:leaderLines`，后者复用 `ChartLines`，其他子元素保留为独立的 `XmlNode`。
    - 扩展开关的 `val` 省略时为 `undefined`。原有标准字段 `showLeaderLines` 仍按图表布尔值的规则将空元素读为真。两处开关分别读取，不判断最终显示效果。
  - 严格区分 ChartML 整百分比词法（Strict 必须带 `%`，Transitional 接受裸整数或 `%`）与 Strict 禁止 `<c:legacyDrawingHF>` 的约束。
