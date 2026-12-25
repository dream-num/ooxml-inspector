# `@ooxml-inspector/drawingml` 模块设计

`@ooxml-inspector/drawingml` 是供格式层（`@ooxml-inspector/xlsx`、`@ooxml-inspector/pptx` 及后续 `docx`）复用的内部共享包，按命名空间分别处理 **DrawingML Main（`a:`，§20.1）**、**DrawingML Diagram（`dgm:`，§21.4）**、**DrawingML Chart（`c:`，§21.2）**、**图示绘图（`dsp:`，MS-ODRAWXML §2.10）**、**图示布局扩展（MS-ODRAWXML §2.28、§2.32）**、**图表样式与配色（`cs:`，MS-ODRAWXML §5.15）** 与 **ChartEx（`cx:`，MS-ODRAWXML §5.22）**。终端用户通过格式包或 `ooxml-inspector` 访问，不直接依赖本包。

- 整体架构与分层边界：[../architecture.md](../architecture.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范调研与实测档案：`docs/research/drawingml/`

## 1. 职责与包边界

| 归属 `@ooxml-inspector/drawingml` | 留在对应格式包（如 `@ooxml-inspector/xlsx`、`@ooxml-inspector/pptx`） |
| --- | --- |
| 独立 DrawingML Part 解析：`parseThemePart()`（`a:theme`）、`parseThemeOverridePart()`（`a:themeOverride`）、`parseTableStylesPart()`（`a:tblStyleLst`）、`parseDiagramDataPart()`（`dgm:dataModel`）、`parseDiagramDrawingPart()`（`dsp:drawing`）、`parseDiagramLayoutPart()`（`dgm:layoutDef`）、`parseDiagramColorsPart()`（`dgm:colorsDef`）、`parseDiagramQuickStylePart()`（`dgm:styleDef`）、`parseChartDrawingPart()`（`c:userShapes`）、`parseChartPart()`（`c:chartSpace`）、`parseChartExPart()`（`cx:chartSpace`）、`parseChartStylePart()`（`cs:chartStyle`）、`parseChartColorStylePart()`（`cs:colorStyle`） | 各格式专属宿主与锚点：`xdr:wsDr`（Excel）、`wp:`（Word）、`p:`（PPT） |
| 宿主无关的 `a:` 子树流式读取器：`readDrawingColor`、`xfrm`、`spPr`、`blipFill`、`txBody`、`lstStyle` 等 | 格式专属映射与 Facade：Excel `StyleColor.theme` 0–11 映射、主题色计算、画布对象门面 |
| 错误类型 `DrawingMlError`（`INVALID_THEME` / `INVALID_DRAWING` / `INVALID_CHART`）与纯文本辅助 `drawingTextBodyToPlainText` | 格式包按需重导出返回值涉及的纯数据类型、`DrawingMlError` 与 `drawingTextBodyToPlainText` |
| 跨格式共享 Part 诊断与缓存基础设施：`PartDiagnostic` / `PartDiagnosticCode`、`PartParseContext`、`PartStore`（保持 `@ooxml-inspector/opc` 格式无关） | 各格式包通过 `createXmlPartBase` 复用并对外重导出 `PartDiagnostic` / `PartDiagnosticCode` 与顶层只读 `diagnostics()` 聚合 |

依赖方向严格单向：`@ooxml-inspector/drawingml` 仅依赖 `@ooxml-inspector/xml` 与 `@ooxml-inspector/opc`，不含任何 SpreadsheetML / WordprocessingML / PresentationML 业务概念。

## 2. 命名空间与词法通则

- **DrawingML Main（`a:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/main`（`DRAWINGML_MAIN_NS`）
  - Strict：`http://purl.oclc.org/ooxml/drawingml/main`（`DRAWINGML_MAIN_STRICT_NS`）
- **DrawingML Diagram（`dgm:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/diagram`（`DRAWINGML_DIAGRAM_NS`）
  - Strict：`http://purl.oclc.org/ooxml/drawingml/diagram`（`DRAWINGML_DIAGRAM_STRICT_NS`）
- **[图示布局扩展](./diagrams.md#布局扩展)** 使用 `http://schemas.microsoft.com/office/drawing/2016/11/diagram`（编号）和 `http://schemas.microsoft.com/office/drawing/2016/12/diagram`（样式）。
- **图示绘图（`dsp:`）** 使用 `http://schemas.microsoft.com/office/drawing/2008/diagram`，其 Main 子元素使用 Transitional 命名空间。
- **DrawingML Chart（`c:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/chart`（`DRAWINGML_CHART_NS`）
  - Strict：`http://purl.oclc.org/ooxml/drawingml/chart`（`DRAWINGML_CHART_STRICT_NS`）
- **百分比词法（`ST_*Percentage`）**：
  - Transitional 接受 1/1000 百分点整数（如 `50000`）与带 `%` 字面量（如 `"50%"`）；
  - Strict 仅接受带 `%` 的 `s:ST_*Percentage` 字面量；
  - 内存中统一按十进制精确左移三位折算为千分之一百分点数值（`100000 === 100%`，如 `"12.3456%"` 无损保留为 `12345.6`）。

## 3. 通用建模与错误边界

以下通则适用于本包全部 Part Model 与共享读取器，子专题文档不再逐条重复（完整公开类型与字段以 `dist/*.d.ts` 为单一事实源）：

- **忠实声明与零跨 Part 推导**：可选属性与单个可选子元素省略时为 `undefined`；不查主题样式矩阵、不合并效果/颜色变体、不解析关系目标或推导渲染坐标。
- **扩展、诊断与按需 XML Tree**：独立 Part 实现 `DrawingMlPartModel`（`path`、`rawPart`、`diagnostics: readonly PartDiagnostic[]` 与懒解析缓存的 `xmlDocument()`），共享 `PartDiagnostic` / `PartDiagnosticCode` 类型由本包定义并供格式包重导出。`PartParseContext.warn(code, message, detail?)` 绑定当前 Part 路径，按[统一诊断约定](../architecture.md#part-model-校验宽严分级)记录 `element`、`attribute` 与 `rawValue`。已建模 `<extLst>` 分支按 URI 匹配（GUID 类 URI 忽略大小写匹配并保留原文）；未建模扩展以 `UnknownDrawingExtension`（含独立 `XmlNode`）无损保留，允许真实 Excel 写出的零子元素自闭合 `<ext uri="..."/>`。
- **错误边界**：
  - 结构、顺序、互斥、必填项或词法范围违规立即抛出 `DrawingMlError`（`INVALID_THEME` / `INVALID_DRAWING` / `INVALID_CHART`）。
  - `parseDiagramDataPart`、`parseDiagramDrawingPart`、`parseDiagramLayoutPart`、`parseDiagramColorsPart`、`parseDiagramQuickStylePart`、`parseTableStylesPart`、`parseChartDrawingPart`、`parseChartPart`、`parseChartExPart`、`parseChartStylePart`、`parseChartColorStylePart` 与共享 `a:` 读取器遇到畸形 XML 或非法 UTF-8 时原样透出 `XmlError`；`parseThemePart` 与 `parseThemeOverridePart` 会将 XML 语法错误包装为 `DrawingMlError('INVALID_THEME', ..., { cause })`。

## 4. 专题索引

- [main.md](./main.md)：DrawingML Main（`a:`）——颜色基元、`ThemePart`、`ThemeOverridePart`、表格与 `TableStylesPart`、几何与自定义路径、非视觉属性/锁定/样式引用、填充/线条/图片效果/3D、文本框/列表样式/段落/字体。
- [diagrams.md](./diagrams.md)：SmartArt 图示数据、点、连接、布局定义与变量、配色、快速样式与绘图缓存。
- [charts.md](./charts.md)：图表族——`ChartDrawingPart`（`cdr:`）、`ChartPart`（`c:`）、`ChartExPart`（`cx:`）、`ChartColorStylePart` 与 `ChartStylePart`（`cs:`）。
