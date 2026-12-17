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

### 3.3 通用图形、图片与文本框读取器（`src/main/geometry.ts`、`shape-geometry.ts`、`shape-props.ts`、`text-body.ts`、`text-bullet.ts`、`text-font.ts`）

- 几何与变换：`DrawingCoordinate`、`DrawingPoint2D`、`DrawingSize2D`、`DrawingTransform2D`、`DrawingGroupTransform2D`、`DrawingRelativeRect` 及 `parseDrawingCoordinate` / `parsePositiveCoordinate` / `readDrawingPoint2D` / `readDrawingSize2D` / `readDrawingTransform2D` / `readDrawingGroupTransform2D` / `readDrawingRelativeRect`。
- 自定义几何：`DrawingCustomGeometry`、`DrawingGeomGuide`、`DrawingAdjustHandle`、`DrawingConnectionSite`、`DrawingAdjPoint2D`、`DrawingPath2D`、`DrawingPathCommand`。
- 非视觉属性与视觉属性：`DrawingNonVisualProps`、`DrawingFill`、`DrawingGradientStop`、`DrawingBlip`、`DrawingStretchInfo`、`DrawingTileInfo`、`DrawingBlipFill`、`DrawingLineProperties`、`DrawingPresetGeometry`、`DrawingShapeProperties`、`DrawingGroupShapeProperties` 及对应 `read*` 流式读取器。
- 文本框：`DrawingTextBody`、`DrawingTextBodyPr`、`DrawingTextListStyle`、`DrawingTextParagraph`、`DrawingTextParagraphPr`、`DrawingTextRun`、`DrawingTextRunPr`、`DrawingTextFont`、`readDrawingTextBody` 与纯文本提取函数 `drawingTextBodyToPlainText`。
- 项目符号与编号：`DrawingTextBullet`、`DrawingTextAutonumberScheme`、`DrawingTextBulletColor`、`DrawingTextBulletSize`、`DrawingTextBulletFont`。

`readDrawingShapeProperties` 读取绘图和图表的 `spPr`。`prstGeom` 与 `custGeom` 互斥，可以同时省略。预设形状名称沿用字符串，两个分支都保留调整值列表 `avLst`。可选列表省略时为 `undefined`，空列表为 `[]`。自定义几何必须声明 `pathLst`。每条路径的 `commands` 保留文件顺序，按 `type` 区分。移动和直线的 `pt` 为单点，二次和三次贝塞尔曲线的 `pt` 分别为二元组和三元组，终点排在最后。

可调整坐标和角度的联合类型允许导向值名称。范围内的整数读为数字，带单位的坐标、`3cd4` 等引用及超出整数范围的 token 保留为字符串。`path.w` 与 `path.h` 只接受范围内的非负整数。公式 `fmla` 保留 XML 属性文本，不解析引用或求值。见[形状几何与调整值](../research/drawingml/main/custom-geometry.md)。

`DrawingBlipFill.tile` 和 `stretch` 互斥。两者均可为 `undefined`，空的 `a:tile` 则保留为所有属性均为 `undefined` 的 `DrawingTileInfo`。解析器不补 Office 继承值。缩放按第 2 节的百分比规则读取，允许负值，保留换算后的小数部分，避免按 Excel 重存时的精度截断。见[平铺属性实测](../research/drawingml/main/tile.md)。

`DrawingTextBody.lstStyle` 区分省略和空列表。默认段落属性 `defPPr` 和 `lvl1pPr` 至 `lvl9pPr` 各自使用 `DrawingTextParagraphPr`。按元素名保留不连续的级别，避免把第三层误读为第二层。列表本身的 `extLst` 独立保留。即使 Excel 重存时清空某些[列表样式](../research/drawingml/main/list-styles.md)，读取时仍保留文件中的声明，不合并到段落或生成编号。

段落与域各自保留 `pPr`。其中的 `defRPr`、片段的 `rPr` 和段尾的 `endParaRPr` 共用 `DrawingTextRunPr`。未声明默认字符属性时为 `undefined`，空元素保留为空声明。各处格式独立读取，不合成继承值。段落属性和字符属性的扩展分别保留在各自的 `extLst` 中。字距的单位和图表区、图例的差异见[段落默认字符格式与字距](../research/drawingml/main/paragraph-defaults.md)。

`DrawingTextParagraphPr` 分别保留 `bulletColor`、`bulletSize`、`bulletFont` 和 `bullet`。四组各自以元素名作 `type`，省略为 `undefined`，显式跟随文字和取消项目符号均保留。自动编号的 XML 属性 `type` 读为 `autoNumType`，不补起始值或生成序号。图片引用复用 `DrawingBlip`，不加载目标图片。项目符号不写入纯文本。

`buSzPts` 以百分之一磅计。`buSzPct` 按第 2 节统一为千分之一百分点。两版都接受 25% 至 400% 的整百分数。Transitional 另接受 25000 至 400000 的整数，覆盖 Excel 原生写出。这两种表示使用相同的比例，等值输入重存时写成相同整数。原始拼写可在所属 Part 的 XML Tree 核对。见[项目符号与编号的规范及实测](../research/drawingml/main/paragraph-bullets.md)。

字符属性的 `latin`、`ea`、`cs` 和 `sym` 分别返回 [`DrawingTextFont`](../research/drawingml/main/text-fonts.md) 或 `undefined`。字体名称从 `typeface` 读取，保留空串与主题占位名称。可选的 `panose` 保留十六进制字母大小写，`pitchFamily` 遵循 XSD 枚举，`charset` 保留有符号值。省略时不补默认值。主题中的 `ThemeFont` 与字符属性共用字体声明和属性校验。

### 3.4 图表 Part（`src/chart/`）

- `parseChartPart(part: Part): ChartPart`
- `ChartPart`（实现 `DrawingMlPartModel`，提供 `path`、`rawPart` 与懒解析缓存的 `xmlDocument()`）：
  - 顶层属性：`date1904`、`lang`、`roundedCorners`、`style`（1–48）、`clrMapOvr`、`pivotSource`、`protection`、`chart`、`spPr`、`txPr`、`externalData`、`printSettings`、`userShapesRId`、`extLst: readonly DrawingExtension[]`（按 `dml-chart.xsd` `CT_Extension`，`uri` 可选；尽管 XSD 的 `<xsd:any processContents="lax"/>` 默认 `minOccurs="1"`，真实 Excel 会写出零子元素的自闭合 `<c:ext uri="..."/>`，因此刻意不对未知 `<c:ext>` 强校验子元素个数，仅在后续为特定 URI 强类型建模时校验其载荷结构）。
  - `chart: Chart`：`title`（`ChartTx` 支持 `strRef` 与 `rich` 复用 `DrawingTextBody`）、`autoTitleDeleted`、`view3D`、`plotArea`、`legend`、`plotVisOnly`、`dispBlanksAs`、`showDLblsOverMax`。
  - `plotArea: ChartPlotArea`：`layout`、`charts: readonly ChartPlot[]`（覆盖 ECMA-376 全部 16 种图表元素及组合图顺序）、`axes: readonly ChartAxis[]`（`catAx`/`valAx`/`dateAx`/`serAx`）、`dTable`、`spPr`。
  - 数据源与系列细节：`ChartNumDataSource`、`ChartAxDataSource`（含 `multiLvlStrRef`）、`ChartSerTx`、`ChartDataLabels`/`ChartDataLabel`、`ChartDataPoint`、`ChartMarker`、`ChartTrendline`、`ChartErrorBars`。
  - 严格区分 ChartML 整百分比词法（Strict 必须带 `%`，Transitional 接受裸整数或 `%`）与 Strict 禁止 `<c:legacyDrawingHF>` 的约束。
