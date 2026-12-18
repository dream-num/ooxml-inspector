# @ooxml-inspector/xlsx

[English](./README.md) | 中文

纯 TypeScript 实现的只读 SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`）检查库，既提供高层语义查询，又无损保留底层 OOXML 细节；内部组合 `@ooxml-inspector/opc`、`@ooxml-inspector/xml`、`@ooxml-inspector/formula` 与 `@ooxml-inspector/drawingml`，提供单入口 `openWorkbook`。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/xlsx
```

## 快速开始

```ts
import { openWorkbook } from '@ooxml-inspector/xlsx';

const wb = openWorkbook(bytes);
const ws = wb.worksheet('Sheet1');

if (ws) {
    // 1. Facade：查单元格、语义值、公式、区域与跨 Part 超链接/批注
    const cell = ws.cell('C1');
    console.log(cell.ref, cell.formula()?.text, cell.valueType, cell.value);
    const style = cell.style();
    console.log(style?.font?.name, style?.font?.bold, style?.font?.color?.rgb);
    console.log(style?.fill?.patternType, style?.fill?.fgColor?.rgb);
    console.log(style?.border?.bottom?.hasLine, style?.border?.bottom?.color?.rgb);
    console.log(style?.numFmt.id, style?.numFmt.formatCode);

    // 2. Part Model：经 ws.parts 与 .partModel 下钻原始 OOXML 属性
    const frozenPane = ws.parts.worksheet.sheetViews[0]?.pane;
    const xf = cell.declaredStyle()?.partModel;
    console.log(frozenPane?.state, xf?.numFmtId);

    // 3. XML Tree：检查 <mc:AlternateContent>
    console.log(ws.xmlDocument().findFirst('AlternateContent')?.rawStr());
}

// 4. OPC：沿工作簿关系定位透视缓存定义
const book = wb.parts.workbook;
for (const { cacheId, rId } of book.pivotCaches) {
    console.log(cacheId, book.rawPart.resolveRel(rId)?.path);
}
```

## 三层检查视图（Facade → Part Model → XML Tree）

按当前检查任务的粒度选择视图：常见查询直接用 **Facade**，需要核对原始 OOXML 属性时下钻 **Part Model**，检查未建模特性或私有扩展时按需展开 **XML Tree**（配合底层 OPC `Package`）。

| 视图 | 适用场景 | 入口与特性 |
| --- | --- | --- |
| **Facade**（`F*` 高层语义） | 查页签、普通工作表、图表工作表、激活页签、定义名称、样式、表格、区域矩阵、单元格值、公式、超链接、数据验证和条件格式（标准与 x14）、批注、绘图对象、行列、合并区域 | `FWorkbook`、`FWorksheet`、`FChartsheet`、`FSheet`、`FRange`、`FCell`、`FRow`、`FCol`、`FFormula`、`FDrawingObject`（`FDrawingShape`、`FDrawingPicture`、`FDrawingConnector`、`FDrawingGroupShape`、`FDrawingGraphicFrame`、`FDrawingContentPart`）、`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、`FNumberFormat`、`FFont`、`FFill`、`FBorder`、`FAlignment`、`FProtection`、`FStyleColor`、`FHyperlink`、`FDataValidation`、`FConditionalFormatting`、`FConditionalFormattingRule`、`FComment`、`FThreadedComment`；大小写不敏感查找、稀疏坐标定位、MCE 分支展开与跨 Part 语义解引用 |
| **Part Model**（OOXML 忠实模型） | Facade 未封装、核对原始 OOXML 属性（样式、主题、绘图、图表、富文本 runs、自定义视图、冻结窗格、模拟分析方案、筛选、合并计算、条件格式、数据验证、表格、批注、线程批注、metadata、calcChain、文档属性、文件共享设置、外部链接、图表页签等），或读取 `extLst` 扩展 | `wb.parts.*`、`ws.parts.*`、`cs.parts.*` 及元素级 `.partModel`；流式直出纯数据对象，1:1 对齐 OOXML 命名，省略属性保持 `undefined`，`extLst` 提供强类型分支与 `XmlNode` 无损回退 |
| **XML Tree**（按需只读树） | 检查未建模特性、`<mc:AlternateContent>`、子元素级扩展或包内其他 Part | `xmlDocument()` 按需懒解析并缓存命名空间感知的 `XmlDocument` / `XmlNode`；`wb.rawPackage` 直接访问整包任意条目与 `.rels` |

## API 概览

### 打开工作簿

- `openWorkbook(bytes, options?)` / `FWorkbook.open(bytes, options?)`：同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流。`OpenWorkbookOptions.maxUncompressedBytes` 默认 200 MiB。

### Facade（`F*` 常规查询）

- **`FWorkbook`**
  - 全页签视图（0-based `tabIndex` 与 OOXML `activeTab`/`localSheetId` 一致；按名查找大小写不敏感）：`tabs`（零解析 `readonly WorkbookTab[]`）、`hasSheet(name)`、`sheet(name)`、`sheetAt(tabIndex)`、`sheets()`、`activeSheet()`（按 `bookViews[0]?.activeTab ?? 0` 返回 `FSheet = FWorksheet | FChartsheet`）。
  - 过滤投影 — 普通工作表（大小写不敏感）：`worksheetNames`、`hasWorksheet(name)`、`worksheet(name)`、`worksheetAt(index)`、`worksheets()`。
  - 过滤投影 — 图表工作表（大小写不敏感）：`chartsheetNames`、`hasChartsheet(name)`、`chartsheet(name)`、`chartsheetAt(index)`、`chartsheets()`。
  - 工作簿级跨表查找与语义辅助：`definedName(name, options?)`、`definedNames(options?)`（表局部名称遮蔽同名全局名称）、`table(name)`、`tables()`、`person(id)`、`sharedStrings()`（解码后的共享字符串数组，单趟 `ST_Xstring` 解码并排除 `<rPh>` 拼音节点）、`date1904`。
  - `defaultStyle()` 查询默认单元格格式（`cellXfs[0]`）。缺少样式表或该记录时返回 `undefined`。默认格式可以与常规命名样式不同。
  - `namedStyles()` 按文件顺序列出所有声明，包括隐藏和未命名项。`namedStyle(name)` 按文件中的名称查找，忽略大小写。`normalStyle()` 按内建 ID 0 查找常规声明。`namedStyle(name)` 和 `normalStyle()` 均在查无匹配时返回 `undefined`，匹配多条时抛出 `INVALID_STYLES`。
  - Part Model 与 XML/OPC 下钻入口：`parts`（`WorkbookParts`：`workbook`、`connections()`、`sharedStrings()`、`styles()`、`theme()`、`chartStyle(chart)`、`chartColorStyle(chart)`、`metadata()`、`calcChain()`、`coreProperties()`、`extendedProperties()`、`customProperties()`、`externalLinks()`、`pivotCacheDefinition(cacheId)`、`pivotCacheDefinitions()`、`pivotCacheRecords(cacheId)`、`slicerCaches()`、`persons()`）、`xmlDocument()`、`rawPart`、`rawPackage`。
- **`FWorksheet`**（`kind: 'worksheet'`、`tabIndex`）
  - 基本信息与范围：`name`、`sheetId`、`state`、`path`、`dimension()`、`usedRange()`、`mergedRanges()`。
  - 坐标、区域与稀疏遍历：`cell(ref | row, col)`、`range(ref | r1, c1, r2, c2)`、`iterCells()`、`row(n)`、`col(index | letter)`（非法坐标抛 `XlsxError('INVALID_CELL_REF')`）。
  - 表级实体查询：`tables()`、`table(name)`、`hyperlinks()`、`dataValidations()`、`conditionalFormattings()`、`comments()`、`threadedComments()`、`drawingObjects()`、`shapes()`、`pictures()`。
  - 下钻入口：`parts`（`WorksheetParts`：`worksheet`、`tables()`、`queryTables()`、`formControlProperties(rId?)`、`pivotTables()`、`comments()`、`threadedComments()`、`slicers()`、`drawing()`、`charts()`、`chartExs()`）、`xmlDocument()`、`rawPart`。
- **`FRow` / `FCol`**
  - 合法坐标总能取得句柄。用 `exists` 判断是否有行或列声明，用 `partModel` 读取原始记录。
  - `ws.row(2).height`、`ws.col('B').width` 和两者的 `hidden` 均保留省略状态（`undefined`）。
- **`FStyle`**
  - `wb.defaultStyle()` 查询工作簿默认格式。`cell.style()` 查询坐标的基础样式。已有单元格记录时使用其 XF，即使记录为空。没有记录时先看启用 `customFormat` 的行，再看最后一条覆盖该列的声明。选中记录省略索引或没有适用记录时取 XF 0。
  - `index`、`partModel` 提供原始 XF 索引与记录。`namedStyle` 反查关联的命名样式。字体、填充和边框省略 ID 时读取集合首项，集合为空时返回 `undefined`。`numFmt` 始终返回 `FNumberFormat`，其 `id` 默认 0。对齐和保护保留省略状态。
  - 隐式默认没有对应 XF 时返回 `undefined`。显式引用损坏时仍抛出 `INVALID_STYLES`。不展开 XF 继承、条件格式或表格样式。自定义表格和透视表样式可从 `wb.parts.styles()?.tableStyles` 读取。
- **`FDeclaredStyle`**
  - `cell.declaredStyle()`、`ws.row(2).declaredStyle()`、`ws.col('B').declaredStyle()` 仅查各自显式引用的 XF。索引省略时返回 `undefined`，显式 0 读取首项。
  - `index` 和 `partModel` 分别提供索引和原始 XF。`namedStyle` 按显式引用反查命名样式。省略的组件引用保留为 `undefined`，包括 XF 省略 `numFmtId` 时的 `numFmt`。
  - XF 缺失或组件索引越界时，访问对应记录或组件会抛出 `INVALID_STYLES`。
- **`FNamedStyle`**
  - `partModel` 保留名称声明及其修订标识和扩展，`xf` 指向 `cellStyleXfs[xfId]`。字体、填充、边框、数字格式、对齐和保护按该定义直接读取，保留省略状态。局部修改可能使 `cell.style()?.numFmt.id` 与 `cell.style()?.namedStyle?.numFmt?.id` 不同。
  - 声明的 `xfId` 越界时，`namedStyles()`、`namedStyle(name)` 和 `normalStyle()` 仍能返回该声明。访问 `xf` 或依赖它的属性时才抛出 `INVALID_STYLES`。
  - 单元格、行和列的 `declaredStyle()?.namedStyle` 只按显式 `xfId` 反查。`FStyle.namedStyle` 在 `xfId` 省略时按索引 0 反查，该索引可能对应自定义样式。没有匹配声明时返回 `undefined`。显式引用越界或多条声明共享同一索引时，反查抛出 `INVALID_STYLES`。
- **`FDifferentialStyle`**：由 `rule.style()` 按需解析 `styles.dxfs[dxfId]` 或内联 `x14:dxf` 得到的差量格式视图。复用 `FFont`、`FFill`、`FBorder`、`FAlignment`、`FProtection`，并直接封装内联 `numFmt`，省略组件保持 `undefined`；缺少 `xl/styles.xml` 时仍可解析内联 `x14:dxf` 颜色。
- **`FFont` / `FStyleColor`**
  - `style.font` 提供 `name`、`size`（磅）、`bold`、`italic`、`underline`、`strike`、`vertAlign`、`scheme` 和 `color`，保留省略状态。`partModel` 指向原始 `Font`。
  - `font.color?.rgb` 返回应用 `tint` 后的六位大写 RGB，例如 `FF0000`。基色取自 ARGB 的颜色通道、文件内主题或索引调色板。用 `font.color?.partModel` 检查原始 `StyleColor`，包括八位 ARGB 和主题引用。
  - 自动色、系统索引 64/65、来源冲突或缺少可用基色时，`rgb` 返回 `undefined`。主题槽位或调色板索引越界时，读取 `rgb` 抛出 `INVALID_STYLES`。填充和边框中的颜色同样使用 `FStyleColor`。
- **`FFill`**
  - 图案填充可直接读取 `patternType`、`fgColor` 和 `bgColor`。纯色取 `fill.fgColor?.rgb`。渐变通过 `fill.gradient`（`FGradientFill`）查询，`stops` 按文件顺序提供各个 `FGradientStop` 的 `position` 和 `color`。
- **`FBorder`**
  - 每条已声明的边返回 `FBorderSide`，例如 `border.bottom`。只有声明了 `none` 以外的线型时，`hasLine` 才为 `true`。空节点的 `hasLine` 为 `false`，省略的侧边为 `undefined`。通过 `style` 和 `color` 分别查询线型和颜色。
- **`FAlignment` / `FProtection`**
  - `style.alignment` 保留 `textRotation` 和 `readingOrder` 的数字编码。`style.protection` 提供 `locked` 和 `hidden` 的声明值，不判断单元格能否编辑。
  - 省略节点时返回 `undefined`。空节点仍有门面对象，省略的属性为 `undefined`，显式的 `0` 和 `false` 原样保留。通过 `partModel` 访问 XF 内嵌的 `CellAlignment` 或 `CellProtection`。
- **`FNumberFormat`**
  - `id` 是数字格式编号。`partModel` 返回文件中匹配的 `NumFmt`，没有显式定义时返回 `undefined`。
  - `formatCode` 优先读取显式定义，否则按 OOXML 通用内建表查询。例如编号 2 得到 `0.00`，编号 14 得到 `mm-dd-yy`。表外编号（如 27）没有显式定义时返回 `undefined`。查询不使用本机地区设置，也不生成显示文本。
  - 同一编号有多条定义时，仍可读取 `id`。访问 `partModel` 或 `formatCode` 时抛出 `INVALID_STYLES`。
- **`FRange`**
  - 边界：`worksheet`、`ref`、`startRow`、`startCol`、`endRow`、`endCol`、`rowCount`、`colCount`。
  - 读取与遍历：`values()`、`cells()`、`iterCells()`（稀疏）、`iterRows()`、`iterCols()`、`contains(ref | row, col)`。
- **`FCell`**
  - 坐标与语义值：`worksheet`、`ref`、`row`、`col`、`exists`、`partModel`、`value`、`valueType`、`richText`。
  - 公式查询：`formula()` 返回 `FFormula | undefined`（含 `type`、`text`、`range`、`isMaster`、`masterRef`、`si`、`isDynamic`、`partModel`、`masterPartModel`）。共享公式（`si`）从属格按主格自动偏移展开（越界对齐 Excel XML 加载回绕行为）；数组与模拟运算表非首格（含 `ref` 内缺失 `<c>` 的坐标）自动反查所属主格；动态数组按需经 `cm` 与 `xl/metadata.xml` 解引用 `XLDAPR`。损坏的共享组或展开共享公式时的语法错误抛出 `INVALID_FORMULA`（将 `FormulaError` 保留于 `cause`），悬空 `cm` 元数据引用抛出 `INVALID_METADATA`。
  - 公式格的 `value` 读取文件中的缓存结果，不执行重算。可从 `ws.parts.worksheet.sheetCalcPr` 查看工作表的重算请求。
  - 反查：`mergedRange()`、`hyperlink()`、`comment()`、`threadedComments()`、`table()`、`dataValidations()`、`conditionalFormattings()`。`dataValidations()` 返回 `ws.dataValidations()` 中命中该坐标的对象，缺失单元格也可查询。`cell.conditionalFormattings()` 复用命中的块，缺失单元格也可反查。
- **`FHyperlink` / `FComment` / `FThreadedComment` / `FThreadedCommentMention`**：跨 Part 解引用后的表内实体视图，均保留 `.partModel` 下钻。超链接的 `partModel` 分别保留修订标识和关系编号。
- **`FDataValidation`**：由 `ws.dataValidations()` 按文档顺序返回（先标准规则，再各根级 x14 扩展规则），`cell.dataValidations()` 复用其中命中该坐标的同一对象。保留 `sqref`、`uid`、`formula1`、`formula2` 和 `list` 文本，提供解析后的 `ranges`（`FRange[]`），按 ECMA-376 / MS-XLSX 补全默认值（`showDropDown` 不取反），并通过 `source: 'standard' | 'x14'` 区分 `partModel` 的原始类型（`DataValidation` / `X14DataValidation`）。
- **`FConditionalFormatting` / `FConditionalFormattingRule`**：由 `ws.conditionalFormattings()` 按文档顺序返回（先标准块，再含独立规则的根级 x14 块），`cell.conditionalFormattings()` 复用命中该坐标的同一块对象。保留 `sqref`、解析后的 `ranges`（`FRange[]`，省略 `sqref` 时为空数组）与 `formulas`，补全 ECMA-376 / MS-XLSX 默认值（`aboveAverage` 为 `true`，`pivot`/`stopIfTrue`/`percent`/`bottom`/`equalAverage` 为 `false`），按 GUID 将补充型 x14 规则挂载到标准规则的 `x14Extension`，通过 `rule.style()` 按需解引用差量格式，并通过 `source: 'standard' | 'x14'` 区分 `partModel` 类型。
- **`FDrawingObject`**（`FDrawingShape` / `FDrawingPicture` / `FDrawingConnector` / `FDrawingGroupShape` / `FDrawingGraphicFrame` / `FDrawingContentPart`）：由 `ws.drawingObjects()` 与 `cs.drawingObjects()` 按文档顺序展开锚点位和对象位 `<mc:AlternateContent>`（含 ChartEx `cx1`/`cx2`、切片器与 `a14`）后返回，保留组合层级（`FDrawingGroupShape.children()`）。顶层对象携带 `anchor: FDrawingAnchor`（保留原始 0-based 坐标，补全 `editAs` 与 `clientData` 规范默认值），组合子对象 `anchor` 为 `undefined`。形状提供 `text()` 与 `isTextBox`，图片按需解引用 `imagePart()` / `imageLink()`，图形框架按需解引用 `chart()` / `chartEx()`（复用工作簿图表缓存），内容部件按需解引用 `targetPart()`。`shapes()` 与 `pictures()` 返回直接顶层子集，不拍平组合。
- **`FChartsheet`**（`kind: 'chartsheet'`、`tabIndex`）
  - 基本信息、绘图对象与下钻入口：`name`、`sheetId`、`state`、`path`、`drawingObjects()`、`shapes()`、`pictures()`、`parts`（`ChartsheetParts`：`chartsheet`、`drawing()`、`charts()`、`chartExs()`）、`xmlDocument()`、`rawPart`。
- **`FSheet`**：判别联合 `FWorksheet | FChartsheet`（`sheet.kind === 'worksheet' | 'chartsheet'`）。
- **`resolveCellValue(cell, sharedStrings?, partPath?)`**：脱离 `FWorksheet` 单独解析任意 Part Model `Cell` 的语义值。
- **`richTextToPlainText(richText)`**：从单个 `RichText` 提取纯文本（排除 `<rPh>` 东亚注音）。
- **`drawingTextBodyToPlainText(textBody)`**：从 DrawingML `DrawingTextBody` 提取纯文本。列表样式可从 `textBody.lstStyle` 单独读取。

### Part Model（OOXML 忠实模型）

所有 Part 模型均继承 `XmlPartModel`（含 `path`、`rawPart` 与按需懒解析缓存的 `xmlDocument()`），未按需访问的关联 Part 不会提前解析：

| OOXML Part | 访问入口 | 模型类型 |
| --- | --- | --- |
| `xl/workbook.xml` | `wb.parts.workbook` | `WorkbookPart` |
| `xl/sharedStrings.xml` | `wb.parts.sharedStrings()` | `SharedStringsPart` |
| `xl/styles.xml` | `wb.parts.styles()` | `StylesPart` |
| `xl/worksheets/sheet*.xml` | `ws.parts.worksheet` | `WorksheetPart` |
| `xl/tables/table*.xml` | `ws.parts.tables()` | `TablePart` |
| `xl/queryTables/queryTable*.xml` | `ws.parts.queryTables()` | `QueryTablePart` |
| `xl/pivotTables/pivotTable*.xml` | `ws.parts.pivotTables()` | `PivotTablePart` |
| `xl/comments*.xml` | `ws.parts.comments()` | `CommentsPart` |
| `xl/metadata.xml` | `wb.parts.metadata()` | `MetadataPart` |
| `xl/calcChain.xml` | `wb.parts.calcChain()` | `CalcChainPart` |
| `xl/connections.xml` | `wb.parts.connections()` | `ConnectionsPart` |
| `docProps/core.xml` | `wb.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `wb.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `wb.parts.customProperties()` | `CustomPropertiesPart` |
| `xl/externalLinks/externalLink*.xml` | `wb.parts.externalLinks()` | `ExternalLinkPart` |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `wb.parts.pivotCacheDefinition(cacheId)` 或 `wb.parts.pivotCacheDefinitions()` | `PivotCacheDefinitionPart` |
| `xl/pivotCache/pivotCacheRecords*.xml` | `wb.parts.pivotCacheRecords(cacheId)` | `PivotCacheRecordsPart` |
| `xl/slicerCaches/slicerCache*.xml` | `wb.parts.slicerCaches()` | `SlicerCacheDefinitionPart` |
| `xl/chartsheets/sheet*.xml` | `cs.parts.chartsheet` | `ChartsheetPart` |
| `xl/threadedComments/threadedComment*.xml` | `ws.parts.threadedComments()` | `ThreadedCommentsPart` |
| `xl/persons/person.xml` | `wb.parts.persons()` | `PersonsPart` |
| `xl/theme/theme*.xml` | `wb.parts.theme()` | `ThemePart` |
| `xl/ctrlProps/ctrlProp*.xml` | `ws.parts.formControlProperties(rId)` 或 `ws.parts.formControlProperties()` | `FormControlPropertiesPart` |
| `xl/slicers/slicer*.xml` | `ws.parts.slicers()` | `SlicersPart` |
| `xl/drawings/drawing*.xml` | `ws.parts.drawing()`、`cs.parts.drawing()` | `DrawingPart` |
| `xl/charts/chart*.xml` | `ws.parts.charts()`、`cs.parts.charts()` | `ChartPart` |
| `xl/charts/chartEx*.xml` | `ws.parts.chartExs()`、`cs.parts.chartExs()` | `ChartExPart` |
| `xl/charts/style*.xml` | `wb.parts.chartStyle(chart)` | `ChartStylePart` |
| `xl/charts/colors*.xml` | `wb.parts.chartColorStyle(chart)` | `ChartColorStylePart` |

各 Part 内部的子元素结构与枚举类型均按 ECMA-376（线程批注、人员目录、动态数组、表单控件属性、透视表定义扩展、计算特性、工作簿属性与兼容版本扩展、x14 迷你图、数据验证、条件格式（数据条、色阶、图标集与内联差量格式）、切片器引用、视图与缓存、切片器与时间线样式按 `[MS-XLSX]`，ChartEx、图表样式与配色按 `[MS-ODRAWXML]`）原始标签/属性命名并从本包导出。含 `<extLst>` 的 Part Model 以判别联合暴露扩展条目：已建模扩展提供强类型分支（如 `MetadataPart` 中的 `DynamicArrayPropertiesExtension`），未建模扩展通过 `UnknownExtension`（`{ type: 'unknown', uri, node: XmlNode }`）无损保留。检查切片器引用时，在 `wb.parts.workbook.extLst` 中查找 `slicerCaches` 分支，在 `ws.parts.worksheet.extLst` 中查找 `slicerList` 分支。具体字段以 TypeScript 类型定义（`.d.ts`）和 IDE 自动补全为准。

`PivotCacheDefinitionPart.extLst` 中的 `[MS-XLSX]` 扩展 `dataSourceClean` 记录保存时的同步声明。即使标记为真，缓存记录也可能仍是旧值。

`parts.drawing()?.anchors` 按文件顺序返回直接锚点与顶层 `mc:AlternateContent` 分支，保留各选择（同时提供原始 `requires` 前缀与解析后的 `requiresNamespaces` URI）和回退条目。条目的 `type` 为 `alternateContent` 时，可读取各分支的 `anchors`；直接锚点则提供 `object`，锚点内部对象也可包含分支。`parts.charts()` 读取普通图表，`parts.chartExs()` 读取扩展图表，两者均按锚点和分支顺序返回结果并保留重复引用。图形框架的 `graphic.slicers` 按文档顺序列出切片器视图引用。将任一图表传给 `wb.parts.chartStyle(chart)` 读取样式，或传给 `wb.parts.chartColorStyle(chart)` 读取配色，缺少对应关系时返回 `undefined`。

### 错误处理

- `XlsxError`（附带 `code: XlsxErrorCode` 与可选 `path`/`cellRef`）：遇到缺失或非法的工作簿（含向 `definedName()`/`definedNames()` 传入跨工作簿 `FSheet` 实例）、工作表、图表工作表、切片器视图与缓存、绘图（含 `ws.parts.drawing()` / `cs.parts.drawing()` 内部遇到的对象锁定、连接线端点、形状几何、文本、填充和效果校验错误，包装为 `INVALID_DRAWING` 并通过 `cause` 保留原始 `DrawingMlError`，以及 `FDrawingPicture.imagePart()`、`FDrawingPicture.imageLink()`、`FDrawingContentPart.targetPart()` 遇到的损坏图片或内部目标关系；省略可选 `embed` / `link` 时返回 `undefined`）、公式（损坏的共享公式组，或展开共享公式时将原始 `FormulaError` 保留于 `cause` 的语法错误，均抛出 `INVALID_FORMULA`）、共享字符串、样式、表格、表单控件属性、连接、查询表、透视表、批注、线程批注、人员目录、元数据、计算链、扩展/自定义属性、外部链接、透视缓存定义、透视缓存记录或单元格坐标/值结构时抛出。
- `DrawingMlError`（重导出自 `@ooxml-inspector/drawingml`，附带 `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`）：由 `wb.parts.theme()`（包括 `FStyleColor.rgb` 触发的主题查询，`INVALID_THEME`）及 `parts.charts()`、`parts.chartExs()`、`FDrawingGraphicFrame.chart()`、`FDrawingGraphicFrame.chartEx()`（省略 `chartRId` / `chartExRId` 时返回 `undefined`）、`wb.parts.chartStyle(chart)` 或 `wb.parts.chartColorStyle(chart)`（`INVALID_CHART`）在遇到非法主题/图表结构或损坏图表关系时直接抛出（`docProps/core.xml` 错误由 `@ooxml-inspector/opc` 抛出 `OpcError`；XML 语法错误由 `@ooxml-inspector/xml` 抛出 `XmlError`）。

## 许可

MIT
