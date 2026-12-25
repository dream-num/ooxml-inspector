# `@ooxml-inspector/xlsx` Facade 专项设计

本文档定义 `@ooxml-inspector/xlsx` 的 **Facade（高层只读语义门面，`src/facade/*`）** 的设计取舍、核心契约与反查不变量。模块总览与 Part Model 见 [README.md](../README.md)，规范术语见 [CONTEXT.md](../../../../CONTEXT.md)。

## 1. 职责边界与核心取舍

Facade 建立在 Part Model 纯数据内存对象之上，仅做内存编排、跨 Part 解引用与便捷查询，不重复触碰 ZIP 或重新解析 XML，也不向 Part Model 回写任何派生状态。

1. **`F*` 前缀与三层入口显式对称**
   - Facade 实体统一采用 `F*` 前缀（`FWorkbook`、`FWorksheet`、`FChartsheet`、`FSheet`、`FRange`、`FCell`、`FRichValue`、`FRow`、`FCol`、`FTable`、`FTableColumn`、`FFormula`、`FDrawingObject` / `FDrawingShape` / `FDrawingPicture` / `FDrawingConnector` / `FDrawingGroupShape` / `FDrawingGraphicFrame` / `FDrawingContentPart`、`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、`FNumberFormat`、`FFont`、`FFill`、`FBorder`、`FAlignment`、`FProtection`、`FStyleColor`、`FHyperlink`、`FDataValidation`、`FConditionalFormatting`、`FConditionalFormattingRule`、`FComment`、`FThreadedComment`），与 1:1 OOXML Part Model（`WorkbookPart`、`WorksheetPart`、`Cell`、`CellFormula`、`Hyperlink`、`DrawingPart` 等）清晰区隔。入口函数（`openWorkbook`）与选项类型（`OpenWorkbookOptions`）不加 `F` 前缀。
   - **Part 级下钻统一经 `.parts`**：`wb.parts`、`ws.parts`、`cs.parts` 收拢各层级的 1:1 OOXML Part Model 按需懒加载入口。
   - **元素级下钻统一经 `.partModel`**：`cell.partModel`、`link.partModel`、`comment.partModel`、`tc.partModel` 直达底层忠实对象。
   - **XML Tree 与 OPC 容器**：统一经 `xmlDocument()`、`rawPart`、`rawPackage` 访问。

2. **全页签视图与过滤投影分离**
   - `FWorkbook.tabs` 按 `workbook.xml` 的 `<sheets>` 原序保留全部页签，0-based `tabIndex` 与 `activeTab`、`localSheetId` 同坐标系。[显式空关系标识](../parts/workbook-and-worksheet.md#1-工作簿扩展文件共享与视图)的页签归为 `other`，不推测目标或构造空表。`sheets()` 只列出已建模的 `FWorksheet | FChartsheet`，`sheet()`、`sheetAt()`、`activeSheet()` 命中该空标识页签时返回 `undefined`。
   - `worksheets()` / `worksheet()` / `worksheetAt()` / `worksheetNames` 与 `chartsheets()` / `chartsheet()` / `chartsheetAt()` / `chartsheetNames` 明确作为按类型的过滤投影。
   - 所有按名查找（页签、定义名称、命名样式、表格）与人员 GUID 查找均大小写不敏感。
   - 页签、定义名称（含作用域定位与局部遮蔽）、命名样式和表格共用 `normalizeName`，原始声明不变。依据 Excel for Mac 16.115.3（16.115.26112915，zh_CN）的[页签](../../../research/xlsx/workbook.md#unicode-名称匹配)与[定义名称](../../../research/xlsx/defined-names.md#unicode-名称匹配)实测，先转小写，再对无点 `ı`（U+0131）以外的片段转大写。这样 `KISA` 只匹配 `Kisa`，`İ` 与 `I` 分开，同时保留 `ß/ẞ/SS`、`Σ/σ/ς`、`Ä/ä`、`Ж/ж` 各组等价。查找键不依赖运行时区域。其他平台与区域、图表工作表、命名样式和表格的这些 Unicode 边界未单独在 Excel 实测。

3. **按需轻量句柄与缺失格语义**
   - 底层流式解析只产出纯数据 `Cell`（保存在 `WorksheetPart.rows`）。`FCell` 与 `FRange` 仅在调用时轻量创建，不预先为整表分配句柄。
   - 即使 XML `<sheetData>` 中不存在对应 `<c>`（`cell.exists === false`、`cell.partModel === undefined`），`ws.cell('C2')` 仍返回合法只读 `FCell` 句柄：`value` 为 `null`、`valueType` 为 `'empty'`，且公式（多格数组与模拟运算表）、合并区域、超链接、批注、线程批注、表格、数据验证与条件格式反查照常生效，绝不修改或污染 `ws.usedRange()` 与 `ws.iterCells()`。

4. **`dimension()` 与 `usedRange()` 对称共存**
   - `ws.dimension()` 按需把 [Part 中的引用原文](../parts/workbook-and-worksheet.md#3-工作表数据与高级区块) 解析为 `FRange`，坐标从 1 开始，端点包含在内。省略 `dimension` 时返回 `undefined`。例如 `<dimension ref="a1:c2"/>` 的 `ws.parts.worksheet.dimension?.ref` 为 `a1:c2`，`ws.dimension()?.ref` 为 `A1:C2`。整行、整列简写展开到网格边界，例如 `1:5` 对应 `A1:XFD5`，不影响 `usedRange()`。
   - `ws.usedRange()` 按 `<sheetData>` 中实际存在的 `<c>` 计算最小外接矩形（空表时为 `undefined`），与 `ws.iterCells()` 覆盖范围一致；
   - 两者均返回 `FRange | undefined`，方便在导出检查中直接对照声明边界与真实数据边界（例如 Excel 在空表写出 `<dimension ref="A1"/>` 时，`dimension()?.ref === 'A1'` 而 `usedRange() === undefined`）。

## 2. 核心 API 契约

### 2.1 工作簿与页签（`src/facade/workbook/`、`chartsheet.ts`）

```ts
export type OpenWorkbookOptions = OpenPackageOptions;
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook;

export type FSheet = FWorksheet | FChartsheet;
export type WorkbookTabKind = 'worksheet' | 'chartsheet' | 'other';

export interface WorkbookTab {
    readonly tabIndex: number;
    readonly kind: WorkbookTabKind;
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
}

export interface WorkbookDefinedNameOptions {
    /** 目标工作表作用域（页签名或同工作簿 `FSheet` 实例；大小写不敏感）。 */
    readonly sheet?: string | FSheet;
    /** 为 `true` 时仅匹配指定表的局部定义名称，不回退全局。 */
    readonly localOnly?: boolean;
}

export interface WorkbookParts {
    readonly workbook: WorkbookPart;
    slicerCaches(): readonly SlicerCacheDefinitionPart[];
    timelineCaches(): readonly TimelineCacheDefinitionPart[];
    sharedStrings(): SharedStringsPart | undefined;
    styles(): StylesPart | undefined;
    featurePropertyBags(): FeaturePropertyBagsPart | undefined;
    theme(): ThemePart | undefined;
    chartDrawing(chart: ChartPart): ChartDrawingPart | undefined;
    chartStyle(chart: ChartPart | ChartExPart): ChartStylePart | undefined;
    chartColorStyle(chart: ChartPart | ChartExPart): ChartColorStylePart | undefined;
    chartThemeOverride(chart: ChartPart | ChartExPart): ThemeOverridePart | undefined;
    metadata(): MetadataPart | undefined;
    richValueData(): RichValueDataPart | undefined;
    richValueStructure(): RichValueStructurePart | undefined;
    richValueTypes(): RichValueTypesPart | undefined;
    richValueRels(): RichValueRelsPart | undefined;
    calcChain(): CalcChainPart | undefined;
    volatileDependencies(): VolatileDependenciesPart | undefined;
    connections(): ConnectionsPart | undefined;
    xmlMaps(): XmlMapsPart | undefined;
    coreProperties(): CoreProperties | undefined;
    extendedProperties(): ExtendedPropertiesPart | undefined;
    customProperties(): CustomPropertiesPart | undefined;
    externalLinks(): readonly ExternalLinkPart[];
    /** 只加载工作簿 x15:pivotTableReferences 显式引用的透视表，按声明顺序保留重复项。 */
    pivotTables(): readonly PivotTablePart[];
    pivotCacheDefinition(cacheId: number): PivotCacheDefinitionPart | undefined;
    pivotCacheDefinitions(): readonly PivotCacheDefinitionPart[];
    pivotCacheRecords(cacheId: number): PivotCacheRecordsPart | undefined;
    persons(): PersonsPart | undefined;
}

export interface ChartsheetParts {
    readonly chartsheet: ChartsheetPart;
    drawing(): DrawingPart;
    drawingHF(): DrawingPart | undefined;
    legacyDrawingHF(): VmlDrawingPart | undefined;
    charts(): readonly ChartPart[];
    chartExs(): readonly ChartExPart[];
    diagramData(): readonly DiagramDataPart[];
    diagramDrawings(): readonly DiagramDrawingPart[];
    diagramLayouts(): readonly DiagramLayoutPart[];
    diagramColors(): readonly DiagramColorsPart[];
    diagramQuickStyles(): readonly DiagramQuickStylePart[];
}

export class FWorkbook {
    readonly date1904: boolean;
    readonly tabs: readonly WorkbookTab[];
    readonly worksheetNames: readonly string[];
    readonly chartsheetNames: readonly string[];
    readonly parts: WorkbookParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;

    static open(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook;
    /** 先汇总 rawPackage.diagnostics()（全部 .rels，按归档顺序），再按首次加载顺序汇总已缓存业务 Part 的诊断，不触发额外解析。 */
    diagnostics(): readonly PartDiagnostic[];
    xmlDocument(): XmlDocument;

    hasSheet(name: string): boolean;
    sheet(name: string): FSheet | undefined;
    sheetAt(tabIndex: number): FSheet | undefined;
    sheets(): readonly FSheet[];
    activeSheet(): FSheet | undefined;

    hasWorksheet(name: string): boolean;
    worksheet(name: string): FWorksheet | undefined;
    worksheetAt(index: number): FWorksheet | undefined;
    worksheets(): readonly FWorksheet[];

    hasChartsheet(name: string): boolean;
    chartsheet(name: string): FChartsheet | undefined;
    chartsheetAt(index: number): FChartsheet | undefined;
    chartsheets(): readonly FChartsheet[];

    definedName(name: string, options?: WorkbookDefinedNameOptions): DefinedName | undefined;
    definedNames(options?: WorkbookDefinedNameOptions): readonly DefinedName[];
    defaultStyle(): FStyle | undefined;
    namedStyles(): readonly FNamedStyle[];
    namedStyle(name: string): FNamedStyle | undefined;
    normalStyle(): FNamedStyle | undefined;
    table(name: string): FTable | undefined;
    tables(): readonly FTable[];
    person(id: string): Person | undefined;
    sharedStrings(): readonly string[];
}

export class FChartsheet {
    readonly kind = 'chartsheet' as const;
    readonly tabIndex: number;
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
    readonly path: string;
    readonly rawPart: Part;
    readonly parts: ChartsheetParts;

    drawingObjects(): readonly FDrawingObject[];
    shapes(): readonly FDrawingShape[];
    pictures(): readonly FDrawingPicture[];
    xmlDocument(): XmlDocument;
}
```

### 2.2 工作表、区域与单元格（`src/facade/worksheet/`）

```ts
export type CellValueType = 'empty' | 'number' | 'string' | 'boolean' | 'error';
export type CellValue = number | string | boolean | null;
export interface ResolvedCellValue {
    readonly value: CellValue;
    readonly valueType: CellValueType;
}
export interface ResolveCellValueOptions {
    readonly sharedStrings?: readonly string[];
    readonly partPath?: string;
    readonly date1904?: boolean;
}
export function resolveCellValue(
    cell: Cell,
    options?: ResolveCellValueOptions,
): ResolvedCellValue;

export interface WorksheetParts {
    readonly worksheet: WorksheetPart;
    tables(): readonly TablePart[];
    singleXmlCells(): SingleXmlCellsPart | undefined;
    pivotTables(): readonly PivotTablePart[];
    queryTables(): readonly QueryTablePart[];
    comments(): CommentsPart | undefined;
    threadedComments(): ThreadedCommentsPart | undefined;
    drawing(): DrawingPart | undefined;
    legacyDrawing(): VmlDrawingPart | undefined;
    drawingHF(): DrawingPart | undefined;
    legacyDrawingHF(): VmlDrawingPart | undefined;
    namedSheetViews(): NamedSheetViewsPart | undefined;
    charts(): readonly ChartPart[];
    formControlProperties(): readonly FormControlPropertiesPart[];
    formControlProperties(rId: string): FormControlPropertiesPart | undefined;
    slicers(): readonly SlicersPart[];
    timelines(): readonly TimelinesPart[];
    chartExs(): readonly ChartExPart[];
    diagramData(): readonly DiagramDataPart[];
    diagramDrawings(): readonly DiagramDrawingPart[];
    diagramLayouts(): readonly DiagramLayoutPart[];
    diagramColors(): readonly DiagramColorsPart[];
    diagramQuickStyles(): readonly DiagramQuickStylePart[];
}

export class FWorksheet {
    readonly kind = 'worksheet' as const;
    readonly tabIndex: number;
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
    readonly path: string;
    readonly rawPart: Part;
    readonly parts: WorksheetParts;

    dimension(): FRange | undefined;
    usedRange(): FRange | undefined;
    mergedRanges(): readonly FRange[];
    cell(ref: string): FCell;
    cell(row: number, col: number): FCell;
    range(ref: string): FRange;
    range(startRow: number, startCol: number, endRow: number, endCol: number): FRange;
    iterCells(): IterableIterator<FCell>;
    row(rowNumber: number): FRow;
    col(col: number | string): FCol;
    tables(): readonly FTable[];
    table(name: string): FTable | undefined;
    hyperlinks(): readonly FHyperlink[];
    dataValidations(): readonly FDataValidation[];
    conditionalFormattings(): readonly FConditionalFormatting[];
    comments(): readonly FComment[];
    threadedComments(): readonly FThreadedComment[];
    drawingObjects(): readonly FDrawingObject[];
    shapes(): readonly FDrawingShape[];
    pictures(): readonly FDrawingPicture[];
    xmlDocument(): XmlDocument;
}

export class FRange {
    readonly worksheet: FWorksheet;
    readonly ref: string;
    readonly startRow: number;
    readonly startCol: number;
    readonly endRow: number;
    readonly endCol: number;
    readonly rowCount: number;
    readonly colCount: number;

    values(): CellValue[][];
    cells(): FCell[][];
    iterCells(): IterableIterator<FCell>;
    iterRows(): IterableIterator<FCell[]>;
    iterCols(): IterableIterator<FCell[]>;
    contains(ref: string): boolean;
    contains(row: number, col: number): boolean;
}

export class FCell {
    readonly worksheet: FWorksheet;
    readonly ref: string;
    readonly row: number;
    readonly col: number;
    readonly exists: boolean;
    readonly partModel: Cell | undefined;
    readonly value: CellValue;
    readonly valueType: CellValueType;
    readonly richText: RichText | undefined;

    richValue(): FRichValue | undefined;
    formula(): FFormula | undefined;
    declaredStyle(): FDeclaredStyle | undefined;
    style(): FStyle | undefined;
    mergedRange(): FRange | undefined;
    hyperlink(): FHyperlink | undefined;
    comment(): FComment | undefined;
    threadedComments(): readonly FThreadedComment[];
    table(): FTable | undefined;
    dataValidations(): readonly FDataValidation[];
    conditionalFormattings(): readonly FConditionalFormatting[];
}
```

#### 单元格富值与内嵌图片

`cell.richValue()` 通过[值元数据](../../../research/xlsx/metadata.md)读取 `FRichValue`。缺失格、`vm` 省略或为 0 时直接返回 `undefined`，不读取元数据。它与 `formula()` 所用的 `cm` 独立，不改变 `cell.value`、`valueType` 或 `richText`。例如[图片样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/local-images.xlsx)中 A1 和 B2 共用红图，C3 为蓝图，三格的标量值均为 `#VALUE!`。

1. 按 [Excel 实测](../../../research/xlsx/rich-values.md)，`vm` 和 `rc.t` 分别从 1 开始选取 `valueMetadata` 块和 `metadataTypes` 条目。检查块内所有 `rc.t`，仅对 `XLRICHVALUE` 按零基 `rc.v` 读取同名 `futureMetadata.bk`。无此类型记录时返回 `undefined`。缺少元数据、索引越界、缺少同名容器或匹配的块中找不到 `rvb` 扩展时抛出 `INVALID_METADATA`。
2. 块级 `extLst` 中的 `rvb.i` 对应 `FRichValue.index`，从 0 开始选取[富值数据](../parts/rich-values.md)的 `rv`，再按零基 `rv.s` 选取结构。索引越界或值与结构键数量不同时抛出 `INVALID_RICH_VALUE`。同一工作簿按 `index` 复用成功解析的门面，失败不缓存。
3. `typeName` 取自结构的 `t`。`properties` 按位置配对 `k` 与 `v`，每个 `FRichValueProperty` 保留键名 `name` 和 Part Model 已解码的字符串 `rawValue`，不自动转换类型。`property(name)` 优先精确匹配键名，未命中时忽略大小写，按声明顺序返回首个匹配项。按 MS-XLSX §2.7.34–35，省略 `k.t` 时 `keyType` 为 `'d'`，省略 `fb.t` 时 `fallback.type` 为 `'n'`。`fallback.value` 保留正文，未声明 `fb` 时 `fallback` 为 `undefined`。原始声明分别见 `partModel` 与 `structurePartModel`。

只有 `cell.richValue()?.imagePart()` 解引用单元格内嵌图片。类型名不等于 `_localImage` 时返回 `undefined`，不读取图片关系表。对于本地图片，按[必需键实测](../../../research/xlsx/rich-values.md#回退值键类型与大小写)精确匹配 `_rvRel:LocalImageIdentifier`，要求显式声明 `k.t="i"`。以非负整数值从 0 开始选取 `richValueRel.xml` 的 `rel`，再按该项的 `r:id` 从该部件的出向关系中查找内部 `image` 目标，返回 OPC `Part`。关系文件的排列顺序不参与选取。

`FCell.richValue()` 解引用富值数据和结构、`FRichValue.imagePart()` 解引用图片关系表时，缺失目标以及悬空、外部、重复或冲突关系统一报 `INVALID_RICH_VALUE`，原有的 `INVALID_RICH_VALUE_*` 关系错误保留在 `cause` 中。若错误来自单个部件自身的声明或结构，则分别原样透出 `INVALID_RICH_VALUE_DATA`、`INVALID_RICH_VALUE_STRUCTURE` 或 `INVALID_RICH_VALUE_RELS`。

图片标识键、索引或关系无效（包括外部目标、关系类型错误、悬空 ID 和缺失图片）时抛出 `INVALID_RICH_VALUE`。**缺少 `richValueRel.xml` 或图片索引越界时，Excel 实测打开显示 `#FIELD!`**。门面按统一 fail-fast 约定在 `imagePart()` 抛出 `INVALID_RICH_VALUE`，仍可通过 `rv.property('_rvRel:LocalImageIdentifier')?.rawValue` 无损检查原始索引。

#### 日期单元格

`FCell.value`、`FCell.valueType` 和 `FRange.values()` 统一经 `resolveCellValue` 按需读取。`t="d"` 与普通数值日期一样返回 Excel 序列号和 `'number'`，不依赖数字格式。`cell.partModel.t` 与 `cell.partModel.v` 仍保留类型和原文。工作表传入 `FWorkbook.date1904`，独立调用时可用 `resolveCellValue(cell, { date1904: true })` 选择 1904 系统，默认 1900 系统。共享字符串表和报错路径也通过同一选项对象传入。

按 [Excel for Mac 实测](../../../research/xlsx/worksheet/cells.md#日期单元格读取与重存) 处理以下边界。

- 日期为 `YYYY-MM-DD`，可接 `Thh:mm` 或 `Thh:mm:ss`。纯时间须为 `hh:mm:ss`。秒可带十进制小数，按原文精度换算为天，受双精度表示限制。超过三位时不模拟 Excel 实测中不规则的精度损失。末尾 `Z` 不换算时区，24 时整计为一天。
- 1900 系统的 1 月 1 日为 1，虚构的 2 月 29 日为 60。1904 系统的 1 月 1 日为 0。日期早于所选系统首日返回 `{ value: '#VALUE!', valueType: 'error' }`。纯时间不受日期系统影响。
- 缺失或空的 `v` 仍为空值。非空但词法、日历或时间无效（含数字时区偏移）时，读值或类型抛出带 `cellRef` 及可用 `path` 的 `INVALID_CELL_VALUE`，不影响 Part Model 读取。

#### 区域与关联实体

`ws.mergedRanges()` 按需把各合并区域的原文解析为 `FRange`。合并区域和超链接的坐标去掉绝对标记，并展开各自支持的简写。例如单行合并 `1:1` 对应 `A1:XFD1`，整列超链接 `B:B` 对应 `B1:B1048576`。超链接和传统批注通过规范化坐标查找，原文可从各自的 `partModel.ref` 读取。文件中的超链接关系或批注作者索引无效时，错误上下文的 `cellRef` 保留文件中的拼写。

`ws.range(ref)` 接受当前工作表内的单个 A1 地址或矩形区域。列字母不区分大小写，每个端点的列名和行号前都可各带一个 `$`。`$A$1` 返回的 `FRange.ref` 为 `A1`，`$A$1:$C$5`、`$A1:C$5` 和 `a$1:$c5` 均为 `A1:C5`。可直接传入[透视缓存来源](../../../research/xlsx/pivot-cache-definition.md#更改来源引用)的 `ref` 或[条件格式](../../../research/xlsx/worksheet/auto-filter-cf.md#条件格式区域的绝对标记)的单个显式 A1 区域，查询不改写 Part Model 原文。

两种 `ws.range()` 重载的起止坐标都须在 `A1:XFD1048576` 内且行列均不倒置。错位或重复的 `$`、工作表前缀、定义名称、整行整列简写和多区域列表均抛出 `INVALID_CELL_REF`。`ws.cell(ref)` 和 `range.contains(ref)` 仍只接受不带 `$` 的单格地址。

表内跨 Part 语义实体接口（具体字段见 `dist/facade/worksheet/entities.d.ts`、[公式 Facade 专项设计](./formulas.md) 与 [绘图对象 Facade 专项设计](./drawing.md)）：
- `FFormula`：经 `cell.formula()` 返回单元格公式语义视图，自动按 `si` 展开共享公式（越界对齐 Excel XML 回绕）、反查数组/模拟运算表范围归属，并按主格 `cm` 懒加载 `xl/metadata.xml` 判定动态数组，同时保留 `partModel` 与 `masterPartModel`。
- `FDrawingObject`：经 `ws.drawingObjects()` / `cs.drawingObjects()`（及顶层子集投影 `shapes()` / `pictures()`）返回按 MCE 规则展开后的绘图对象门面（`FDrawingShape`、`FDrawingPicture`、`FDrawingConnector`、`FDrawingGroupShape`、`FDrawingGraphicFrame`、`FDrawingContentPart`），顶层对象携带 `anchor: FDrawingAnchor`，支持按需解引用图片、普通图表、ChartEx 与内容部件。
- `FHyperlink`：自动经工作表 `.rels` 解引用外链 URL 或内部目标（`target`），保留 `range`、`location`、`tooltip`、`display`、`partModel`。
- `FComment`：自动经 `CommentsPart.authors[authorId]` 解引用 `author` 并按各段的 `xml:space` 计算 `text`，保留 `richText` 与 `partModel`。`FCell.comment()` 只检查命中批注的作者，`ws.comments()` 检查全部批注。作者索引越界时抛出 `INVALID_COMMENTS`，原始声明仍可通过 `ws.parts.comments()` 读取。
- `FThreadedComment` / `FThreadedCommentMention`：自动经 `wb.person()` 解引用 `author` 与 `@mention` 的 `person`，保留 `createdAt`（`dT`）、`done`、`partModel`。

#### 文本值与原始空白

`FWorkbook.sharedStrings()` 和 `FCell.value` 按[共享字符串](../../../research/xlsx/shared-strings.md)和[工作表单元格](../../../research/xlsx/worksheet/cells.md)的往返结果处理空白。共享与内联字符串在拼接前逐个处理直系 `<t>` 和各段 `<r>/<t>`，排除注音。`preserveSpace === true` 时保留原文，否则只去掉两端的空格、制表符、回车和换行。拼接后不再裁剪。传统批注的 `FComment.text` 复用同一 `CT_Rst` 规则，批注空白未单独在 Excel 实测。

`resolveCellValue()` 对 `t="str"` 的 `<v>` 先解码 `ST_Xstring`，再按 `vPreserveSpace` 应用相同规则。全空白裁剪后仍为字符串 `''`，缺失 `<v>` 时返回空值 `null`。对 `t="s"` 直接取传入的 `wb.sharedStrings()` 条目，保留其中已处理的空白。

`FCell.richText` 和 `FComment.richText` 返回原始富文本。`richTextToPlainText()` 直接拼接这些原文，保留每段的首尾空白。

### 2.3 数据验证（`src/facade/worksheet/data-validation.ts`）

首次通过工作表或单元格查询时，按工作表缓存规则列表，以每条规则的 `ranges` 作为范围索引。先读取[标准规则](../../../research/xlsx/worksheet/hyperlinks-dv-tables.md)，再按文档顺序读取根级 `extLst` 中所有[数据验证扩展](../../../research/xlsx/worksheet/x14-data-validations.md)。每条声明对应一个 `FDataValidation`，不按 `uid` 或区域合并。保留 `sqref` 原文，按声明顺序生成 `FRange[]`。标准规则解析显式端点时去掉绝对标记，将[整行与整列简写](../../../research/xlsx/worksheet/sqref-shorthand.md)展开至网格边界，例如 `B:B` 对应 `B1:B1048576`，`3:5` 对应 `A3:XFD5`。单元格查询按原顺序返回覆盖该坐标的对象，同一规则命中多个区域也只返回一次。

当 x14 规则的 [`xm:sqref` 单独声明 `#REF!`](../../../research/xlsx/worksheet/x14-data-validations.md#失效的目标引用) 时，`ws.dataValidations()` 仍按原序返回该规则，保留 `sqref` 原文，`ranges` 为空数组。任何单元格的 `dataValidations()` 都不会命中该规则。公式中的 `#REF!` 不影响目标区域。

`source` 为 `standard` 时，`partModel` 为 `DataValidation`，可核对[直接声明与全部兼容性分支](../parts/workbook-and-worksheet.md#3-工作表数据与高级区块)。`FDataValidation` 按 [ECMA-376 Part 3 §10.2.1–3 与实测](../../../research/xlsx/worksheet/data-validation-x12ac.md)选择首个 `Requires` 中所有 URI 均受支持的 `Choice`。无匹配时取 `Fallback`，缺少回退时视为空。仅支持以下命名空间：

- 工作表根元素实际使用的 SpreadsheetML 主命名空间，Transitional 为 `http://schemas.openxmlformats.org/spreadsheetml/2006/main`，Strict 为 `http://purl.oclc.org/ooxml/spreadsheetml/main`。解析工作表时一并缓存该 URI，无需构建 XML Tree。
- `x12ac` 扩展命名空间 `http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac`。

`list`、`formula1`、`formula2` 分别优先取选中分支的声明，分支省略的字段沿用直接声明。空串仍是显式声明。例如回退分支中的 `formula1` 可以和直接声明的 `formula2` 共同生效。命中仅含列表的分支时，不从回退分支补入公式。

`source` 为 `x14` 时，`partModel` 为 `X14DataValidation`，可经 `partModel.sqref` 查看跟踪属性，两个公式取自对应的 `xm:f`。两类规则均保留 `uid`、提示和错误文本，公式不求值，`list` 保留 `x12ac:list` 的引号和分隔符，不拆分列表项。

省略的 `type`、`operator`、`errorStyle`、`imeMode` 分别补为 `none`、`between`、`stop`、`noControl`。`allowBlank`、`showDropDown`、`showInputMessage`、`showErrorMessage` 默认为 `false`，`showDropDown` 不取反。原始省略状态保留在 `partModel`。

### 2.4 条件格式（`src/facade/worksheet/conditional-formatting.ts`）

`ws.conditionalFormattings()` 按工作表缓存区域块，先列标准块，再按文档顺序列根级各扩展中含独立规则的 x14 块。块与规则均以 `source` 区分来源。标准块的 `sqref` 保留原文，构造 `ranges` 和反查单元格时忽略列名或行号前的 `$`，整行、整列简写展开至网格边界。`ranges` 保留 `sqref` 的区域顺序，省略时为空数组。单元格只返回命中的同一块对象，重叠区域只计一次，缺失单元格也可反查。

按 [MS-XLSX §2.6.27](../../../research/xlsx/worksheet/x14-data-bars.md)，有 `priority` 的 x14 规则独立列出。无 `priority` 的规则按 GUID [忽略大小写](../../../research/xlsx/worksheet/x14-data-bars.md#关联-guid-的大小写与格式)与标准规则的首个 `cfRuleId` 配对，重复时取首个匹配项，结果见 `x14Extension`。仅配对键转为大写，两处声明保留原始大小写。纯补充块和未配对的补充规则只保留在原始工作表扩展中。

`aboveAverage` 默认为 `true`，`pivot`、`stopIfTrue`、`percent`、`bottom`、`equalAverage` 默认为 `false`。`formulas` 取标准公式或 x14 的 `xm:f`，不求值。数据条、色阶和图标集经 `partModel` 或 `x14Extension` 查看。

`style(): FDifferentialStyle | undefined` 按需解析 [差量格式](./styles.md#10-差量格式)，未声明时返回 `undefined`。仅在解析标准规则的 `dxfId` 时，缺少样式表或索引越界才抛出 `INVALID_STYLES`。

### 2.5 表格与表格列（`src/facade/worksheet/table.ts`）

`wb.tables()` 按工作表顺序汇集 `ws.tables()`，各表内按 `tableParts` 声明顺序保留重复位置。`wb.table(name)`、`ws.table(name)` 按 `displayName` 或 `name` 忽略大小写取首次命中，`cell.table()` 返回首个覆盖该坐标的表格（包括表头、汇总行和缺失格）。这些入口复用同一工作表缓存的 `FTable`。跨工作表引用同一 Part 时共享 `TablePart`，各自保留所属工作表和区域。

| 成员 | `FTable` | `FTableColumn` |
| --- | --- | --- |
| 归属与位置 | `worksheet: FWorksheet` | `table: FTable`，`index` 为从 0 开始的声明位置 |
| 标识与名称 | `id`、可选的 `name`、`displayName` | `id`、`name` |
| 属性与默认值 | `tableType` 默认 `worksheet`，`headerRowCount` 默认 1，`totalsRowCount` 默认 0 | `totalsRowFunction` 默认 `none`，`totalsRowLabel` 保留省略状态 |
| 区域 | `range` 为 `ref` 对应的完整 `FRange`，`headerRange`、`dataRange`、`totalsRange` 按上、中、下切分，空区域为 `undefined` | 同名区域取表格对应区域的第 `index + 1` 列，空区域同样为 `undefined` |
| 原始声明 | `partModel: TablePart` | `partModel: TableColumn` |

`columns()` 按 `tableColumns` 顺序按需构造并缓存列数组。`column(name)` 与表名查询共用 `normalizeName`，返回首个匹配列，未命中返回 `undefined`。[列名实测](../../../research/xlsx/table.md#结构化引用与重名)仅覆盖 ASCII 大小写。表级与列级差量样式 ID 均从 `partModel` 读取。

#### 区域与计数校验

首次查询工作表的表格门面时，逐个构造并校验 `FTable`，全部成功才缓存门面数组。`ws.parts.tables()` 独立缓存原始声明，仍可检查行列冲突及 `ref` 原文。依据 [Excel for Mac 16.118.1 实测](../../../research/xlsx/table.md)，以下情况抛出带表格 Part 路径的 `INVALID_TABLE`。

- 表头或汇总行数大于 1，或二者之和超过区域行数。
- `totalsRowCount=1` 且显式声明 `totalsRowShown=false`（MS-OI29500 §2.1.680 f）。汇总行数为 0 时，无论是否曾显示汇总行都不占用末行。
- 实际 `tableColumns.length` 与区域列数不同。[仅容器 count 不符](../../../research/xlsx/table.md#实际列数与声明计数)不影响切片。

[表头和汇总行恰好占满区域](../../../research/xlsx/table.md#空数据区与异常行数)时，实测 Excel 提示修复。这里采用 MS-OI29500 §2.1.680 h 在省略插入行时允许的等号边界，保留表格并令表格与各列的 `dataRange` 为 `undefined`。切片只依据区域和两项行数，不检查单元格内容或推断插入行。

#### 查询表与连接

- `queryTable(): QueryTablePart | undefined` 只沿该表格的 `rawPart` 查找内部 [queryTable 关系](../../../research/xlsx/query-table.md)，无关系时返回 `undefined`。`ws.parts.queryTables()` 先收集工作表直接关系，再对每个表格引用使用相同的单关系加载逻辑，无需解析表格正文。两者按目标路径复用工作簿缓存。同一表格存在多条查询表关系（即使目标相同）、关系指向外部、目标缺失或查询表结构非法时抛出 `INVALID_QUERY_TABLE`，失败不缓存。
- `connection(): Connection | undefined` 仅在表格声明 `connectionId` 时加载 `wb.parts.connections()`，以数值 ID 相等匹配。无声明、无连接 Part 或未命中均返回 `undefined`，不回退到查询表的连接 ID。[连接声明](../../../research/xlsx/connections.md)中的 `connection/@id` 必填且唯一，按 `unsignedInt` 接受 0 至 4294967295，缺失、越界或重复时透出 `INVALID_CONNECTIONS`。读取不刷新数据或访问外部路径。

## 3. 硬不变量与性能边界

1. **坐标校验 fail-fast**：`ws.cell()`、`ws.range()`、`ws.row()`、`ws.col()` 与 `range.contains()` 收到非正整数、非法 A1/列字母字符串或起止倒置范围时，立即抛出 `XlsxError('INVALID_CELL_REF')`。合法坐标的行列句柄语义见[第 4 节](#4-行列句柄与样式查询)。
2. **共享字符串按需触发与一致报错**：仅在访问 `t="s"` 且含非空 `<v>` 单元格的 `FCell.value` / `FCell.valueType` / `FCell.richText` 时才懒加载 `sharedStrings.xml`；索引非法、缺少 `sharedStrings.xml` 或索引越界统一抛出 `XlsxError('INVALID_SHARED_STRING_INDEX')`。
3. **稀疏安全遍历**：`ws.iterCells()` 与 `range.iterCells()` 直接遍历 `WorksheetPart.rows` 中真实存在的 `<c>`，不按矩形网格展开，对 `A1:XFD1048576` 等整表范围保持 O(实际单元格数) 与常数额外内存；`values()` / `cells()` / `iterRows()` / `iterCols()` 面向已知有界区域的稠密读取。
4. **O(1) 单格批注反查索引**：`WorksheetEntityIndex` 为单格传统批注与单格线程批注建立坐标键 `Map`（首次命中优先），避免遍历 `ws.iterCells()` 时对每格线性扫描批注数组导致 O(N×M) 退化；遇到罕见多格范围线程批注时自动回退范围扫描以保持文档顺序。
5. **线程批注无 `ref` 回复归属**：`[MS-XLSX]` 允许线程回复省略 `ref`、仅通过 `parentId` 挂在父批注下。索引构建时沿 `parentId` 链（带 `visited` 集合防环路）解析有效目标单元格，使其正确命中 `cell.threadedComments()`，同时不篡改 `reply.ref` 与 `partModel.ref`（保持 `undefined`）。
6. **跨工作簿隔离校验**：向 `wb.definedName()` / `wb.definedNames()` 传入不属于当前 `FWorkbook` 的 `FSheet` 实例时抛出 `XlsxError('INVALID_WORKBOOK')`。
7. **绘图 MCE 与图表按需加载**：`parts.drawing()` 的双层 `mc:AlternateContent` 保留规则，以及 `parts.diagram*()` / `parts.charts()` / `parts.chartExs()` / `wb.parts.chartDrawing()` / `wb.parts.chartStyle()` / `wb.parts.chartColorStyle()` / `wb.parts.chartThemeOverride()` 的按需加载与错误边界见 [绘图与工作表控件 Part Model](../parts/drawing-and-controls.md#1-绘图drawingpart与图表按需加载)；高层绘图对象门面的 MCE 折叠规则见 [绘图对象 Facade](./drawing.md)。
8. **关系目标复用缓存**：当同一工作簿内多条关系或多个页签共享同一底层工作表、图表工作表、表格、查询表、透视表、表单控件属性、切片器视图、切片器缓存、传统/线程批注、绘图、SmartArt 图示、图表、图表绘图、图表样式、图表配色、图表主题覆盖或透视缓存 Part 时，`FWorkbook` 与 `WorkbookRelLoader` 按规范化 OPC 路径复用同一只读 Part Model 实例，解析失败不写入缓存。

## 4. 行列句柄与样式查询

行号和列号都从 1 开始。合法坐标始终返回只读句柄，非法坐标抛出 `INVALID_CELL_REF`。调用方可以用同一种方式检查空白位置和已有数据的位置。

| 属性 | `FRow` | `FCol` |
| --- | --- | --- |
| 所属工作表 | `readonly worksheet: FWorksheet` | `readonly worksheet: FWorksheet` |
| 查询坐标 | `readonly row: number` | `readonly col: number` |
| 底层声明 | `readonly partModel: Row \| undefined` | `readonly partModel: Col \| undefined` |
| 声明存在 | `readonly exists: boolean` | `readonly exists: boolean` |
| 尺寸 | `readonly height: number \| undefined`，取自 `Row.ht` | `readonly width: number \| undefined`，取自 `Col.width` |
| 隐藏标记 | `readonly hidden: boolean \| undefined` | `readonly hidden: boolean \| undefined` |

`exists` 等价于 `partModel !== undefined`。行按行号查找 `WorksheetPart.rows`，列按文档顺序选取最后一条覆盖该列的 `Col`（与 Excel 和 `FCell.style()` 一致）。即使 B2 存在，B 列也可能没有对应的 `<col>` 声明。尺寸与隐藏标记保留省略状态，不补工作表默认值。

例如一个 `<col min="2" max="5" width="20" style="3"/>` 覆盖 B 至 E 列。`ws.col('B').col` 为 2，`ws.col('C').col` 为 3，两者共享同一个 `partModel`。句柄按需创建，查询时不展开列范围、不新增行或单元格，`usedRange()` 和 `iterCells()` 的结果保持不变。

`FCell`、`FRow`、`FCol` 统一通过 `declaredStyle(): FDeclaredStyle | undefined` 查询[直接声明的样式](./styles.md#1-直接声明的样式查询)。

`FCell.style(): FStyle | undefined` 查询[单元格坐标样式](./styles.md#2-单元格坐标样式)。即使没有单元格记录，也可以读取该坐标的基础格式。

工作簿可分别查询[默认单元格格式](./styles.md#3-工作簿默认单元格格式)与[命名样式](./styles.md#4-命名样式查询)。`FStyle` 和 `FDeclaredStyle` 均通过 [`namedStyle`](./styles.md#5-从样式反查命名样式) 反查关联的命名样式。三种样式均通过 `numFmt` 查询[数字格式](./styles.md#6-数字格式查询)，通过 `font` 查询[字体与颜色](./styles.md#7-字体与颜色)。
