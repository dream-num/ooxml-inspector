# @ooxml-inspector/xlsx

[English](./README.md) | 中文

面向测试、评测与导出检查的纯 TypeScript 只读 Excel（`.xlsx` / `.xlsm` / `.xltx`）检查库，既提供高层语义查询，又无损保留底层 OOXML 细节，无需手动组合 OPC 或 XML 解析器。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（纯 ESM，无原生编译依赖）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/xlsx
```

若同时需要检查 `.pptx` 或 `.docx`，可直接安装总入口包 `ooxml-inspector`。

## 快速开始

```ts
import { readFileSync } from 'node:fs';
import { openWorkbook } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(readFileSync('report.xlsx'));
const ws = wb.worksheet('Summary');

if (ws) {
    const cell = ws.cell('C2');
    console.log(cell.valueType, cell.value);      // 语义类型与值（自动解引用 sharedStrings）
    console.log(cell.formula()?.text);            // 公式文本（自动展开共享公式）
    console.log(cell.style()?.font?.name);        // 坐标基础样式
    console.log(cell.style()?.numFmt.formatCode); // 数字格式串（含通用内建表）
    console.log(ws.range('A1:C3').values());      // 二维值矩阵
}
```

## 三层检查视图

按检查粒度逐层下钻，未访问的关联 Part 不会提前解析：

| 视图 | 适用场景 | 入口 |
| --- | --- | --- |
| **Facade**（`F*` 高层语义） | 查工作表、单元格值、富值与单元格内嵌图片、公式展开、坐标样式、数据验证与条件格式、绘图对象、超链接与批注 | `openWorkbook()` 返回的 `FWorkbook` 及派生门面 |
| **Part Model**（1:1 OOXML） | 核对原始 OOXML 属性、读取透视表/切片器/查询表/控件等特性，或检查 `<extLst>` 扩展 | `wb.parts.*`、`ws.parts.*`、`cs.parts.*` 与元素级 `.partModel` |
| **XML Tree & OPC** | 检查未建模区块、原始 `<mc:AlternateContent>` 分支或包内任意自定义 Part | `xmlDocument()`（Part 级按需缓存）、`wb.rawPackage` |

## 常见检查任务

### 1. 单元格、公式与工作表规则

```ts
const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary')!;

// 页签、范围与稀疏遍历
console.log(wb.tabs.map((t) => [t.tabIndex, t.kind, t.name]));
console.log(ws.dimension()?.ref, ws.usedRange()?.ref);
for (const cell of ws.iterCells()) {
    console.log(cell.ref, cell.value);
    const rv = cell.richValue();
    console.log(rv?.imagePart()?.path);
}

// 公式：自动展开共享公式，反查数组/模拟运算表主格，按需判定动态数组
const f = ws.cell('D5').formula();
console.log(f?.type, f?.text, f?.isMaster, f?.isDynamic, f?.range?.ref);

// 表格区域使用规范化地址，原始引用保留在 partModel 上。
const table = wb.table('OrdersTable');
console.log(table?.worksheet.name, table?.range.ref, table?.partModel.ref);
console.log(table?.column('Price')?.dataRange?.ref, table?.totalsRange?.ref);

// 数据验证与条件格式（统一涵盖标准规则与 x14 扩展规则）
console.log(ws.cell('B2').dataValidations().map((dv) => [dv.source, dv.type, dv.formula1]));
console.log(ws.cell('B2').conditionalFormattings().map((cf) => [cf.source, cf.rules.length]));

// 行列尺寸、合并区域、超链接与批注
console.log(ws.row(2).height, ws.col('B').width);
console.log(ws.cell('A1').mergedRange()?.ref);
console.log(ws.cell('E2').hyperlink()?.target, ws.cell('E2').comment()?.text);
```

含内嵌图片的单元格仍保留 `cell.value === '#VALUE!'`，图片不会出现在 `ws.pictures()` 返回的浮动图片列表中。

### 2. 坐标样式与直接声明样式

```ts
const cell = ws.cell('B4');

// cell.style()：按 cell → row(customFormat) → col → cellXfs[0] 解析坐标基础样式
const style = cell.style();
console.log(style?.font?.name, style?.font?.bold, style?.font?.color?.rgb);
console.log(style?.fill?.patternType, style?.fill?.fgColor?.rgb);
console.log(style?.border?.bottom?.hasLine, style?.border?.bottom?.style);
console.log(style?.numFmt.id, style?.numFmt.formatCode);
console.log(style?.namedStyle?.name);

// declaredStyle()：仅查当前位置自身显式声明的 XF 索引（省略时为 undefined）
console.log(cell.declaredStyle()?.index, ws.row(4).declaredStyle()?.index);

// 工作簿级默认格式与命名样式
console.log(wb.defaultStyle()?.font?.name, wb.normalStyle()?.name);
```

### 3. 绘图对象、图片与图表

```ts
// drawingObjects() 自动展开受支持的 MCE 分支并保留组合层级（FWorksheet 与 FChartsheet 均支持）
for (const obj of ws.drawingObjects()) {
    if (obj.kind === 'shape') console.log(obj.name, obj.text(), obj.anchor?.type);
    if (obj.kind === 'picture') console.log(obj.name, obj.imagePart()?.path, obj.imageLink());
    if (obj.kind === 'graphicFrame') console.log(obj.chart()?.path, obj.chartEx()?.path);
}

// 页签顶层对象与普通图表关联的部件
console.log(ws.shapes().length, ws.pictures().length);
const chart = ws.parts.charts()[0];
if (chart) {
    console.log(wb.parts.chartDrawing(chart)?.anchors.length);
    console.log(wb.parts.chartStyle(chart)?.id, wb.parts.chartColorStyle(chart)?.meth);
    console.log(wb.parts.chartThemeOverride(chart)?.clrScheme?.accent1);
}
```

### 4. 下钻 Part Model、XML Tree 与 OPC

```ts
import { openWorkbook, richTextToPlainText } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Summary')!;

// Part Model：直接检查 1:1 OOXML 原始声明
console.log(ws.parts.worksheet.sheetViews[0]?.pane?.state);
console.log(ws.parts.tables().map((t) => [t.displayName, t.ref]));
console.log(ws.parts.pivotTables().map((pt) => [pt.name, pt.location.ref]));
console.log(ws.parts.comments()?.commentList.map((c) => [c.ref, richTextToPlainText(c.text)]));

// XML Tree：首次调用按需解析并缓存整个 Part 的 XmlDocument
console.log(ws.xmlDocument().findFirst('extLst')?.rawStr());

// OPC 容器：读取包内任意自定义 Part
console.log(wb.rawPackage.part('/customXml/item1.xml')?.text());
```

## 支持的 Part 一览

所有读取均经 `openWorkbook(bytes, options?)`（`maxUncompressedBytes` 默认 `200 MiB`）进入；完整方法签名、枚举与字段定义见随包发布的 TypeScript 类型声明（`.d.ts`）。除 OPC 的 `CoreProperties` 外，每个 Part 模型均实现 `XmlPartModel`（`path`、`rawPart`、`diagnostics`、`xmlDocument()`），含 `<extLst>` 的模型对已建模扩展返回强类型判别联合，未建模扩展保留为 `UnknownExtension`。

| OOXML Part | 访问入口 | 模型类型 |
| --- | --- | --- |
| `xl/workbook.xml` | `wb.parts.workbook` | `WorkbookPart` |
| `xl/sharedStrings.xml` | `wb.parts.sharedStrings()` | `SharedStringsPart` |
| `xl/styles.xml` | `wb.parts.styles()` | `StylesPart` |
| `xl/featurePropertyBag/featurePropertyBag.xml` | `wb.parts.featurePropertyBags()` | `FeaturePropertyBagsPart` |
| `xl/worksheets/sheet*.xml` | `ws.parts.worksheet` | `WorksheetPart` |
| `xl/chartsheets/sheet*.xml` | `cs.parts.chartsheet` | `ChartsheetPart` |
| `xl/tables/table*.xml` | `ws.parts.tables()` | `TablePart` |
| `xl/tables/tableSingleCells*.xml` | `ws.parts.singleXmlCells()` | `SingleXmlCellsPart` |
| `xl/queryTables/queryTable*.xml` | `ws.parts.queryTables()` | `QueryTablePart` |
| `xl/pivotTables/pivotTable*.xml` | `wb.parts.pivotTables()`（x15 显式引用） / `ws.parts.pivotTables()`（工作表关系） | `PivotTablePart` |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `wb.parts.pivotCacheDefinition(cacheId)` / `pivotCacheDefinitions()` | `PivotCacheDefinitionPart` |
| `xl/pivotCache/pivotCacheRecords*.xml` | `wb.parts.pivotCacheRecords(cacheId)` | `PivotCacheRecordsPart` |
| `xl/slicers/slicer*.xml` | `ws.parts.slicers()` | `SlicersPart` |
| `xl/slicerCaches/slicerCache*.xml` | `wb.parts.slicerCaches()` | `SlicerCacheDefinitionPart` |
| `xl/timelines/timeline*.xml` | `ws.parts.timelines()` | `TimelinesPart` |
| `xl/timelineCaches/timelineCache*.xml` | `wb.parts.timelineCaches()` | `TimelineCacheDefinitionPart` |
| `xl/comments*.xml` | `ws.parts.comments()` | `CommentsPart` |
| `xl/drawings/vmlDrawing*.vml` | `ws.parts.legacyDrawing()` / `ws.parts.legacyDrawingHF()` / `cs.parts.legacyDrawingHF()` | `VmlDrawingPart` |
| `xl/namedSheetViews/namedSheetView*.xml` | `ws.parts.namedSheetViews()` | `NamedSheetViewsPart` |
| `xl/threadedComments/threadedComment*.xml` | `ws.parts.threadedComments()` | `ThreadedCommentsPart` |
| `xl/persons/person.xml` | `wb.parts.persons()` | `PersonsPart` |
| `xl/metadata.xml` | `wb.parts.metadata()` | `MetadataPart` |
| `xl/richData/rdrichvalue.xml` | `wb.parts.richValueData()` | `RichValueDataPart` |
| `xl/richData/rdrichvaluestructure.xml` | `wb.parts.richValueStructure()` | `RichValueStructurePart` |
| `xl/richData/rdRichValueTypes.xml` | `wb.parts.richValueTypes()` | `RichValueTypesPart` |
| `xl/richData/richValueRel.xml` | `wb.parts.richValueRels()` | `RichValueRelsPart` |
| `xl/calcChain.xml` | `wb.parts.calcChain()` | `CalcChainPart` |
| `xl/volatileDependencies.xml` | `wb.parts.volatileDependencies()` | `VolatileDependenciesPart` |
| `xl/connections.xml` | `wb.parts.connections()` | `ConnectionsPart` |
| `xl/xmlMaps.xml` | `wb.parts.xmlMaps()` | `XmlMapsPart` |
| `xl/externalLinks/externalLink*.xml` | `wb.parts.externalLinks()` | `ExternalLinkPart` |
| `xl/ctrlProps/ctrlProp*.xml` | `ws.parts.formControlProperties(rId?)` | `FormControlPropertiesPart` |
| `xl/drawings/drawing*.xml` | `ws.parts.drawing()` / `cs.parts.drawing()` / `ws.parts.drawingHF()` / `cs.parts.drawingHF()` | `DrawingPart` |
| `xl/diagrams/data*.xml` | `ws.parts.diagramData()` / `cs.parts.diagramData()` | `DiagramDataPart` |
| `xl/diagrams/drawing*.xml` | `ws.parts.diagramDrawings()` / `cs.parts.diagramDrawings()` | `DiagramDrawingPart` |
| `xl/diagrams/layout*.xml` | `ws.parts.diagramLayouts()` / `cs.parts.diagramLayouts()` | `DiagramLayoutPart` |
| `xl/diagrams/colors*.xml` | `ws.parts.diagramColors()` / `cs.parts.diagramColors()` | `DiagramColorsPart` |
| `xl/diagrams/quickStyle*.xml` | `ws.parts.diagramQuickStyles()` / `cs.parts.diagramQuickStyles()` | `DiagramQuickStylePart` |
| `xl/theme/theme*.xml` | `wb.parts.theme()` | `ThemePart` |
| `xl/charts/chart*.xml` | `ws.parts.charts()` / `cs.parts.charts()` | `ChartPart` |
| `xl/charts/chartEx*.xml` | `ws.parts.chartExs()` / `cs.parts.chartExs()` | `ChartExPart` |
| `xl/drawings/drawing*.xml` | `wb.parts.chartDrawing(chart)` | `ChartDrawingPart` |
| `xl/charts/style*.xml` | `wb.parts.chartStyle(chart)` | `ChartStylePart` |
| `xl/charts/colors*.xml` | `wb.parts.chartColorStyle(chart)` | `ChartColorStylePart` |
| `xl/theme/themeOverride*.xml` | `wb.parts.chartThemeOverride(chart)` | `ThemeOverridePart` |
| `docProps/core.xml` | `wb.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `wb.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `wb.parts.customProperties()` | `CustomPropertiesPart` |

另导出 3 个独立纯函数：`resolveCellValue`、`richTextToPlainText`、`drawingTextBodyToPlainText`。

对于 `t="d"`，`cell.value` 按工作簿日期系统返回 Excel 序列号，原始 ISO 8601 文本可从 `cell.partModel?.v` 读取。独立调用使用选项对象 `resolveCellValue(cell, { date1904: wb.date1904, sharedStrings, partPath })`，默认采用 1900 日期系统。

## 使用边界

- **不做公式求值与重算**：`cell.value` 始终返回文件缓存值；需要解析公式 AST 或偏移引用时，配合 `@ooxml-inspector/formula`。
- **样式不展开 XF 继承与动态叠加**：`cell.style()` 只解析坐标对应的单条 `cellXfs` 基础格式，不展开 `cellStyleXfs` 的 `apply*` 继承，也不叠加条件格式或表格样式；`numFmt.formatCode` 仅查显式定义与 OOXML 通用内建表，不依赖运行环境地区设置。
- **条件格式与验证来源区分**：`ws.dataValidations()` / `ws.conditionalFormattings()`（及 `FCell` 对应反查）统一覆盖标准规则与独立 `x14` 规则，按 `source: 'standard' | 'x14'` 区分；工作表级迷你图位于 `ws.parts.worksheet.extLst`。
- `wb.parts.chartThemeOverride(chart)` 仅读取本工作簿的普通图表或 ChartEx 自身关联的**图表主题覆盖**，不与工作簿主题合并。无关系时返回 `undefined`。
- **SmartArt** 的五个 `ws.parts.diagram*()` / `cs.parts.diagram*()` 入口按主绘图全部兼容分支的声明顺序读取部件，保留重复引用。`diagramDrawings()` 读取文件中保存的绘图缓存，不执行布局。页眉页脚绘图不参与收集。
- **MCE 分支展开**：`drawingObjects()` 仅返回当前支持命名空间命中的生效分支；需检查全部原始 `mc:Choice` / `mc:Fallback` 分支时，读取 `ws.parts.drawing()?.anchors` 或 `ws.parts.charts()` / `chartExs()`。
- **区分省略与显式值**：Part Model 中未声明的可选属性保持 `undefined`；核对单元格或行列自身是否显式写了样式索引时，使用 `declaredStyle()` 而非 `style()`。

## 错误处理

遇到结构非法、损坏引用或非法坐标时立即抛出类型化错误（不静默修复）：

- **`XlsxError`**（`code: XlsxErrorCode`、`path?`、`cellRef?`、`cause?`）：SpreadsheetML 领域错误；绘图宿主内部触发的 `DrawingMlError` 会包装为 `XlsxError('INVALID_DRAWING', { cause })`，共享公式展开的语法错误会包装为 `XlsxError('INVALID_FORMULA', { cause })`。
- **`DrawingMlError`**（从本包重导出，`code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`、`path?`）：由 SmartArt 图示入口（`parts.diagram*()`）、主题与图表入口（`theme()`、`charts()`/`chartExs()`、`chartDrawing()`、`chartStyle()`、`chartColorStyle()`、`chartThemeOverride()`、`frame.chart()`/`chartEx()` 及主题色查询）直接抛出。
- **`OpcError`**（来自 `@ooxml-inspector/opc`）：ZIP 损坏、超出 `maxUncompressedBytes`、路径穿越或 `docProps/core.xml` 非法。
- **`XmlError`**（来自 `@ooxml-inspector/xml`）：XML 语法错误或非法 UTF-8。

每个 Part 的 `diagnostics` 数组以 `PartDiagnostic` 记录放行的非标准声明。`wb.diagnostics()` 先按归档顺序返回 `wb.rawPackage.diagnostics()` 中的全部 OPC 关系诊断（包括因 `Id` 或 `Target` 缺失或为空而跳过的声明），再按首次加载顺序汇总已缓存的业务 Part 诊断，不触发额外解析。

```ts
import { DrawingMlError, openWorkbook, XlsxError } from '@ooxml-inspector/xlsx';

try {
    const wb = openWorkbook(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(wb.worksheetAt(0)?.cell('A1').value);
} catch (err) {
    if (err instanceof XlsxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## 许可

MIT
