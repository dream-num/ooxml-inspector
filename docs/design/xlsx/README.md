# `@ooxml-inspector/xlsx` 模块总体设计

`@ooxml-inspector/xlsx` 是面向程序化读取、单元测试、评测系统与导出检查的 Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口包。包内部组合 `@ooxml-inspector/opc`、`@ooxml-inspector/xml`、`@ooxml-inspector/formula` 与 `@ooxml-inspector/drawingml`，按 **Facade · Part Model · XML Tree** 三层视图组织。

- 整体架构：[../architecture.md](../architecture.md)
- 基础与共享层：[xml.md](../xml.md) · [opc.md](../opc.md) · [formula.md](../formula.md) · [drawingml/README.md](../drawingml/README.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 Excel 实测档案：[docs/research/README.md](../../research/README.md)

## 1. 三层检查视图与统一通则

```mermaid
flowchart TB
    entry["src/index.ts (最小 @public 导出面)"]
    facade["src/facade/* (Facade: 跑在内存模型上的高层只读语义门面与跨 Part 编排)"]
    parts["src/parts/* (Part Model: 按 OOXML Part 1:1 流式解析的纯只读内存模型 + Part 级按需 XML Tree)"]
    common["src/common/* & src/errors.ts (纯基础工具: namespace / cell-ref / xstring / xml-attr / XlsxError)"]

    entry --> facade
    entry --> parts
    facade --> parts
    parts --> common
```

### Part Model 通用约定（适用于 `parts/` 全部专题）

1. **零跨 Part 耦合**：每个 Part 解析器仅读取自身字节流，产出独立纯只读数据对象；跨 Part 解引用、引用有效性、样式继承、默认样式补全与主题色推导归 `facade/`。
2. **省略与容器**：
   - XSD 必填属性非可选；可选标量与单个可选子元素省略时为 `undefined`（等价统一建模须满足[省略规则](../architecture.md#part-model-的省略规则)）。
   - 纯列表容器省略时返回 `[]`；声明的 `count` 与实际数组长度分开保留，不互相校验或覆盖。显式空容器是否合法以具体元素规则为准（例如 `pivotCaches` 出现时至少含一项）。
3. **纯数据节点与 `<extLst>` 判别联合**：常规子元素不持有 `XmlNode`；已建模扩展按 URI（忽略大小写匹配、保留原文）返回强类型分支，未建模扩展通过 `XmlReader.readNode()` 无损保留为 `UnknownExtension`（`{ type: 'unknown', uri, node }`，允许真实 Excel 写出的零子元素自闭合 `<ext uri="..."/>`）。
4. **Part 级诊断与按需 XML Tree**：每个 Part 级对象实现 `XmlPartModel`（`path`、`rawPart`、`diagnostics: readonly PartDiagnostic[]`、`xmlDocument()`）；`diagnostics` 记录解析该 Part 时放行的非致命规范违背（详见[校验宽严分级](../architecture.md#part-model-校验宽严分级)），首次调用 `xmlDocument()` 懒解析并缓存，失败不缓存。
5. **命名贴近 OOXML**：Part Model 字段沿用规范原名，完整字段与枚举定义以 `dist/*.d.ts` 为单一事实源。

### Facade 通用约定

所有高层语义查询运行在 Part Model 内存对象之上，采用 `F*` 前缀命名；Part 级下钻统一经 `.parts`，元素级下钻统一经 `.partModel`，详细契约见 [facade/README.md](./facade/README.md)。纯函数辅助：`richTextToPlainText`、`drawingTextBodyToPlainText`、`resolveCellValue`。

## 2. Part Model 按需加载与专题路由

| OOXML Part | 顶层类型 | 访问入口 | 加载时机与缓存 | 专题设计 |
| --- | --- | --- | --- | --- |
| `xl/workbook.xml` | `WorkbookPart` | `wb.parts.workbook` | `openWorkbook()` 时流式解析 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/sharedStrings.xml` | `SharedStringsPart` | `wb.parts.sharedStrings()` | 首次调用或 `t="s"` 格读值；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/styles.xml` | `StylesPart` | `wb.parts.styles()` | 首次样式查询；`FWorkbook` 缓存 | [parts/styles.md](./parts/styles.md) |
| `xl/featurePropertyBag/featurePropertyBag.xml` | `FeaturePropertyBagsPart` | `wb.parts.featurePropertyBags()` | 工作簿关系，独立于样式按需加载 | [parts/feature-property-bags.md](./parts/feature-property-bags.md) |
| `xl/worksheets/sheet*.xml` | `WorksheetPart` | `ws.parts.worksheet` | 首次访问该表；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/chartsheets/sheet*.xml` | `ChartsheetPart` | `cs.parts.chartsheet` | 首次访问该表；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/tables/table*.xml` | `TablePart` | `ws.parts.tables()` | 首次表格查询；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/tables/tableSingleCells*.xml` | `SingleXmlCellsPart` | `ws.parts.singleXmlCells()` | 按隐式关系懒加载，按路径复用 | [parts/xml-maps.md](./parts/xml-maps.md) |
| `xl/queryTables/queryTable*.xml` | `QueryTablePart` | `ws.parts.queryTables()` | 首次调用（工作表+表格两条路径）；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/connections.xml` | `ConnectionsPart` | `wb.parts.connections()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/xmlMaps.xml` | `XmlMapsPart` | `wb.parts.xmlMaps()` | 按隐式关系懒加载，按路径复用 | [parts/xml-maps.md](./parts/xml-maps.md) |
| `xl/pivotTables/pivotTable*.xml` | `PivotTablePart` | `wb.parts.pivotTables()` / `ws.parts.pivotTables()` | 工作簿按 x15 显式引用顺序、工作表按隐式关系顺序加载，同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `PivotCacheDefinitionPart` | `wb.parts.pivotCacheDefinition(id)` / `pivotCacheDefinitions()` | 沿标准及 x14、x15 扩展引用按需解析，同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/pivotCache/pivotCacheRecords*.xml` | `PivotCacheRecordsPart` | `wb.parts.pivotCacheRecords(id)` | 沿定义 `.rels` 按需解析；同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/slicers/slicer*.xml` | `SlicersPart` | `ws.parts.slicers()` | 沿 `slicerList` 按需解析；按路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/slicerCaches/slicerCache*.xml` | `SlicerCacheDefinitionPart` | `wb.parts.slicerCaches()` | 沿工作簿扩展按需解析；同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/timelines/timeline*.xml` | `TimelinesPart` | `ws.parts.timelines()` | 按工作表扩展引用顺序加载 | [parts/timelines.md](./parts/timelines.md) |
| `xl/timelineCaches/timelineCache*.xml` | `TimelineCacheDefinitionPart` | `wb.parts.timelineCaches()` | 按工作簿扩展引用顺序加载 | [parts/timelines.md](./parts/timelines.md) |
| `xl/comments*.xml` | `CommentsPart` | `ws.parts.comments()` | 首次批注查询；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/drawings/vmlDrawing*.vml` | `VmlDrawingPart` | `ws.parts.legacyDrawing()` / `ws.parts.legacyDrawingHF()` / `cs.parts.legacyDrawingHF()` | 按页签的显式引用加载，按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/namedSheetViews/namedSheetView*.xml` | `NamedSheetViewsPart` | `ws.parts.namedSheetViews()` | 按工作表隐式关系懒加载，按路径复用 | [parts/named-sheet-views.md](./parts/named-sheet-views.md) |
| `xl/threadedComments/threadedComment*.xml` | `ThreadedCommentsPart` | `ws.parts.threadedComments()` | 首次线程批注查询；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/persons/person.xml` | `PersonsPart` | `wb.parts.persons()` | 首次人员或线程批注查询；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/metadata.xml` | `MetadataPart` | `wb.parts.metadata()` | 首次调用、`FCell.formula()` 查 `cm > 0` 或 `FCell.richValue()` 查 `vm > 0`；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/richData/rdrichvalue.xml` | `RichValueDataPart` | `wb.parts.richValueData()` | 首次调用或 `FCell.richValue()` 命中 `XLRICHVALUE`；独立缓存 | [parts/rich-values.md](./parts/rich-values.md) |
| `xl/richData/rdrichvaluestructure.xml` | `RichValueStructurePart` | `wb.parts.richValueStructure()` | 首次调用或 `FCell.richValue()` 命中 `XLRICHVALUE`；独立缓存 | [parts/rich-values.md](./parts/rich-values.md) |
| `xl/richData/rdRichValueTypes.xml` | `RichValueTypesPart` | `wb.parts.richValueTypes()` | 首次调用，独立缓存 | [parts/rich-values.md](./parts/rich-values.md) |
| `xl/richData/richValueRel.xml` | `RichValueRelsPart` | `wb.parts.richValueRels()` | 首次调用或 `FRichValue.imagePart()`；独立缓存 | [parts/rich-values.md](./parts/rich-values.md) |
| `xl/calcChain.xml` | `CalcChainPart` | `wb.parts.calcChain()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/volatileDependencies.xml` | `VolatileDependenciesPart` | `wb.parts.volatileDependencies()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md#易失依赖) |
| `xl/externalLinks/externalLink*.xml` | `ExternalLinkPart` | `wb.parts.externalLinks()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/ctrlProps/ctrlProp*.xml` | `FormControlPropertiesPart` | `ws.parts.formControlProperties(rId?)` | 按需沿控件关系加载；按路径复用 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md) |
| `xl/drawings/drawing*.xml` | `DrawingPart` | `ws.parts.drawing()` / `cs.parts.drawing()` / `ws.parts.drawingHF()` / `cs.parts.drawingHF()` | 首次绘图查询；按路径缓存 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md) |
| `xl/diagrams/data*.xml` | `DiagramDataPart` | `ws.parts.diagramData()` / `cs.parts.diagramData()` | 按主绘图的 `r:dm` 顺序加载 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md#smartart-图示) |
| `xl/diagrams/drawing*.xml` | `DiagramDrawingPart` | `ws.parts.diagramDrawings()` / `cs.parts.diagramDrawings()` | 按图示数据扩展的顺序，从主绘图关系表加载缓存 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md#smartart-图示) |
| `xl/diagrams/layout*.xml` | `DiagramLayoutPart` | `ws.parts.diagramLayouts()` / `cs.parts.diagramLayouts()` | 按主绘图的 `r:lo` 顺序加载 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md#smartart-图示) |
| `xl/diagrams/colors*.xml` | `DiagramColorsPart` | `ws.parts.diagramColors()` / `cs.parts.diagramColors()` | 按主绘图的 `r:cs` 顺序加载 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md#smartart-图示) |
| `xl/diagrams/quickStyle*.xml` | `DiagramQuickStylePart` | `ws.parts.diagramQuickStyles()` / `cs.parts.diagramQuickStyles()` | 按主绘图的 `r:qs` 顺序加载 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md#smartart-图示) |
| `xl/theme/theme*.xml` | `ThemePart` | `wb.parts.theme()` | 首次主题或主题色查询；`FWorkbook` 缓存 | [../drawingml/main.md](../drawingml/main.md) |
| `xl/charts/chart*.xml` | `ChartPart` | `ws.parts.charts()` / `cs.parts.charts()` | 首次调用；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/charts/chartEx*.xml` | `ChartExPart` | `ws.parts.chartExs()` / `cs.parts.chartExs()` | 首次调用；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/drawings/drawing*.xml` | `ChartDrawingPart` | `wb.parts.chartDrawing(chart)` | 沿普通图表的显式引用加载，按路径缓存 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md) |
| `xl/charts/style*.xml` | `ChartStylePart` | `wb.parts.chartStyle(chart)` | 首次请求该图表样式；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/charts/colors*.xml` | `ChartColorStylePart` | `wb.parts.chartColorStyle(chart)` | 首次请求该图表配色；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/theme/themeOverride*.xml` | `ThemeOverridePart` | `wb.parts.chartThemeOverride(chart)` | 沿普通图表或 ChartEx 自身的关系按需加载，按路径缓存 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md) |
| `docProps/core.xml` | `CoreProperties` | `wb.parts.coreProperties()` | 首次调用；`Package` 缓存 | [../opc.md](../opc.md) |
| `docProps/app.xml` | `ExtendedPropertiesPart` | `wb.parts.extendedProperties()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `docProps/custom.xml` | `CustomPropertiesPart` | `wb.parts.customProperties()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |

## 3. Facade 专题索引

- [facade/README.md](./facade/README.md)：`FWorkbook`、`FWorksheet`、`FChartsheet`、`FRange`、`FCell`、`FRichValue`、`FRow`、`FCol`、实体门面、数据验证与条件格式门面。
- [facade/styles.md](./facade/styles.md)：`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、数字格式与主题色推导。
- [facade/formulas.md](./facade/formulas.md)：`FFormula` 与共享公式/数组/模拟运算表展开。
- [facade/drawing.md](./facade/drawing.md)：`FDrawingObject`、`FDrawingAnchor`、MCE 支持清单与按需关系解引用。

## 4. 错误边界（`XlsxError` 与下层错误透出）

- **透出下层错误**：底层 ZIP/OPC 错误（`OpcError`）、XML 语法/UTF-8 错误（`XmlError`）及本包重导出的 `DrawingMlError` 均原样透出。
  - `INVALID_THEME` 用于 `wb.parts.theme()` 和 `wb.parts.chartThemeOverride(chart)` 的关系或主题声明错误。
  - `parts.diagram*()` 解引用图示关系失败或图示 Part 声明非法时，直接抛出 `DrawingMlError('INVALID_DRAWING')`。图示 Part 的 XML 语法错误原样透出 `XmlError`。主绘图内的 `dgm:relIds` 结构错误仍属于 `XlsxError('INVALID_DRAWING')`。
  - `INVALID_CHART` 用于 `parts.charts()`、`parts.chartExs()`、`wb.parts.chartDrawing(chart)`、`wb.parts.chartStyle(chart)` 和 `wb.parts.chartColorStyle(chart)` 的图表错误。`wb.parts.chartThemeOverride(chart)` 收到非本工作簿加载的图表实例时也抛出此错误。
- **包装绘图错误**：`ws.parts.drawing()` / `cs.parts.drawing()` 内部遇到 `DrawingMlError` 时，统一包装为 `XlsxError('INVALID_DRAWING', ..., { path, cause })`。
- **单 Part 领域错误**：各 OOXML Part 的关系异常（缺失目标、外部目标、重复单值关系）及 Part 内部结构/词法错误，统一抛出与该 Part 1:1 对应的 `XlsxError('INVALID_<PART>')`（完整错误码定义见 [packages/xlsx/src/errors.ts](../../../packages/xlsx/src/errors.ts)，各域校验边界见对应专题文档）。
- **富值门面**解引用富值数据、结构或图片关系表时，若目标缺失，或关系悬空、指向外部、重复或冲突，统一抛出 `INVALID_RICH_VALUE`。若底层已抛出 `INVALID_RICH_VALUE_*` 关系错误，门面将其保留在 `cause` 中。单个部件自身的声明或结构错误仍原样透出 `INVALID_RICH_VALUE_DATA`、`INVALID_RICH_VALUE_STRUCTURE` 或 `INVALID_RICH_VALUE_RELS`。
- **非单 Part 1:1 的特例错误码**：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的工作表 Part 不存在 |
| `INVALID_SHARED_STRING_INDEX` | Facade 解引用 `t="s"` 时索引非法、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_RICH_VALUE` | [单元格富值与内嵌图片](./facade/README.md#单元格富值与内嵌图片)解引用时缺少目标、索引越界、键值无法配对或图片标识与关系无效 |
| `INVALID_CELL_REF` | 任意工作表坐标/区域声明（含自定义视图、透视高级筛选内层、`x14` 扩展、迷你图等）或 Facade 坐标/范围参数非法或起止倒置 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、类型枚举或公式属性非法，或 Facade 读取的[日期单元格](./facade/README.md#日期单元格)值非法 |
| `INVALID_FORMULA` | [共享公式展开](./facade/formulas.md#32-共享公式shared与-si-偏移展开)时遇到缺 `si`、孤儿/重复 `si`、越界、顺序非法，或展开语法触发 `FormulaError`（保留于 `cause`） |
