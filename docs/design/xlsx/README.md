# `@ooxml-inspector/xlsx` 模块总体设计

`@ooxml-inspector/xlsx` 是面向程序化读取、单元测试、评测系统与导出检查的 Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口包。包内部组合 `@ooxml-inspector/opc`、`@ooxml-inspector/xml` 与 `@ooxml-inspector/drawingml`，以流式解析直出纯数据模型、Part 级按需 `xmlDocument()` 以及忠实 Part Model 与 Facade 分离为组织架构。

- 整体架构：[../architecture.md](../architecture.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- DrawingML 共享层设计：[../drawingml.md](../drawingml.md)
- 样式表 Part 设计：[styles.md](./styles.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 Excel 实测档案：`docs/research/xlsx/`（客观事实与代码设计解耦）

## 1. 三层检查视图与职责边界：Facade、Part Model 与 XML Tree

本包围绕“既提供高层语义，又无损保留底层细节”组织单向依赖的代码结构，对外呈现 **Facade → Part Model → XML Tree** 三层渐进检查视图：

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

### Part Model：Part 忠实内存模型（`src/parts/*`）

每个 SpreadsheetML XML Part 对应一个自治子目录，使用 `@ooxml-inspector/xml` 的 `readXmlBytes` / `XmlReader` 以“顶层遍历 + 子模块函数委托”单遍流式解析为 **1:1 忠实于 ECMA-376 Part 1（及 `[MS-XLSX]`）的纯只读数据对象**：

1. **零跨 Part 耦合**：解析 `worksheet` 时不依赖 `sharedStrings`、`styles` 或 `theme`；每个 Part 解析器仅读取自身 XML 字节流，产出独立纯数据。
2. **零信息丢失的省略约定**：
   - 所有 ECMA-376 XSD `use="optional"` 的标量属性与单个可选子元素，在 XML 省略时一律保留为 `undefined`（无损区分“未声明”与“显式写入 `0`/`false`/`none`”）；
   - 仅 XSD `use="required"` 的必填项为非可选类型；
   - 集合容器元素（如 `<cols>`、`<mergeCells>`、`<numFmts>`、`<fonts>`、`<cellXfs>` 等）在 XML 省略或为空时统一返回空数组 `[]`（不对空集合容器抛错）。
3. **子节点保持纯数据，仅未建模扩展回退 `XmlNode`**：`Col`、`Row`、`Cell`、`CellFormula` 等已建模子元素均为纯只读数据，不持有 `XmlNode` 引用，可直接深度比对与序列化；对于 Part 级 `<extLst>`（及 `FutureMetadata` / `FutureMetadataBlock`），已建模扩展以强类型判别联合分支返回并严格校验载荷（如 `DynamicArrayPropertiesExtension`），未建模扩展通过 `XmlReader.readNode()` 无损保留为 `UnknownExtension`（`{ type: 'unknown', uri, node: XmlNode }`，经 `XmlNode.toJSON()` 保证 `JSON.stringify` 无循环引用）。尽管 `sml.xsd` `CT_Extension` 默认 `<xsd:any>` 基数为 `1..1`，真实 Excel 会在同类扩展容器中写出零子元素的自闭合 `<ext uri="..."/>`，因此刻意不对未知 `<ext>` 强校验子元素个数，避免拒收真实工作簿。
4. **统一 Part 级按需 XML Tree（`xmlDocument()`）**：每个 Part 级顶层对象实现 `XmlPartModel`，持有 `path`、`rawPart`，内部保存私有字节快照；首次调用 `xmlDocument()` 时按需解析完整 `XmlDocument` 并缓存，解析失败不缓存。
5. **命名贴近 OOXML**：Part Model 子对象字段直接采用 OOXML 原名（如 `<c>` 的 `t`/`s`/`cm`/`vm`/`ph`/`v`/`is`/`f`，`<row>` 的 `ht`/`s`/`spans`，`<col>` 的 `style`），不人为重命名。

### Facade：高层语义门面（`src/facade/*`）

所有跨 Part 关联、默认值补全、继承层叠与便捷读取一律作为建立在 Part Model 纯数据内存对象之上的**高层只读 Facade**，仅做内存编排与查询，不重复触碰 ZIP 或 XML：

- **按需轻量句柄与单一 Part Model 底层**：底层流式解析仅产出纯数据 `Cell`（保留在 `WorksheetPart.rows` 中，零跨 Part 耦合）。Facade 层按需创建轻量只读句柄 `FCell` / `FRange`（以及 `FHyperlink`、`FComment`、`FThreadedComment`），提供语义值（`value` / `valueType`）、公式、富文本与跨 Part / 区域反查，通过 `.partModel` 下钻到 1:1 OOXML 对象；即使 XML 中不存在 `<c>`（`exists === false`），只读句柄仍可正常查询合并区域、超链接、批注、数据验证与条件格式，且绝不污染 `usedRange()` 或 `iterCells()`。
- **全页签视图与过滤投影分离**：Facade 实体统一采用 `F*` 前缀命名（与 1:1 OOXML Part Model 清晰区分）。`FWorkbook` 统一建模 `FWorksheet`（`kind: 'worksheet'`）与 `FChartsheet`（`kind: 'chartsheet'`），并以判别联合 `type FSheet = FWorksheet | FChartsheet` 表达全 `<sheets>` 页签视图（`tabs`、`sheets()`、`sheet()`、`sheetAt()`、`activeSheet()`），其 0-based `tabIndex` 与 OOXML `activeTab` / `localSheetId` 严格同坐标系；同时提供显式过滤投影 `worksheets()` / `worksheet()` / `worksheetAt()` / `worksheetNames` 与 `chartsheets()` / `chartsheet()` / `chartsheetAt()` / `chartsheetNames`，所有按名查找统一大小写不敏感。
- **三层入口显式对称**：`wb.parts`、`ws.parts`、`cs.parts` 统一收拢各层级 1:1 OOXML Part Model 的按需懒加载入口；元素级句柄统一经 `.partModel` 下钻；XML Tree 与 OPC 容器通过 `xmlDocument()`、`rawPart`、`rawPackage` 访问。
- **坐标 fail-fast、稀疏安全与反查性能不变量**：
  - `ws.cell()`、`ws.range()`、`ws.row()`、`ws.col()` 与 `range.contains()` 对非法坐标、非正整数或倒置范围一律抛出 `XlsxError('INVALID_CELL_REF')`；
  - `ws.iterCells()` 与 `range.iterCells()` 仅遍历 `<sheetData>` 中实际存在的 `<c>`，不物化空格，大范围查询（如 `A1:XFD1048576`）保持 O(实际单元格数) 不发生 OOM；
  - 单格传统批注与单格线程批注按坐标建立 O(1) `Map` 反查索引，避免遍历 `ws.iterCells()` 时退化为 O(N×M)；
  - 线程批注回复若在 XML 中省略可选的 `ref` 属性、仅通过 `parentId` 挂在父批注下，反查索引沿 `parentId` 链（带环路保护）解析目标单元格使其命中 `cell.threadedComments()`，同时原样保留 `reply.ref === undefined` 与 `partModel.ref === undefined`。

## 2. 目录布局

```text
packages/xlsx/
├── src/
│   ├── index.ts                      # 最小 @public 导出面
│   ├── errors.ts                     # XlsxError 与错误码
│   ├── common/
│   │   ├── namespace.ts              # Strict/Transitional 命名空间与关系 URI 匹配
│   │   ├── cell-ref.ts               # A1 坐标、列字母与 ST_Ref / ST_Sqref 解析与格式化
│   │   ├── text.ts                   # ST_Xstring 单趟解码
│   │   ├── xml-attr.ts               # 严格 xsd:* 词法解析与 XML 1.0 空白裁剪
│   │   └── part-base.ts              # XmlPartModel 与私有字节快照懒解析 xmlDocument()
│   ├── parts/                        # Part Model: 各 OOXML Part 的 1:1 流式忠实解析
│   │   ├── shared/                   # RichText / CT_Rst / PhoneticPr、UnknownExtension & readExtLst
│   │   ├── workbook/                 # xl/workbook.xml
│   │   ├── shared-strings/           # xl/sharedStrings.xml（忠实保留 <si> 富文本与 <rPh>）
│   │   ├── styles/                   # xl/styles.xml（详设见 styles.md）
│   │   ├── worksheet/                # xl/worksheets/sheet*.xml（按区块拆分为 1:1 子读取器）
│   │   ├── table/                    # xl/tables/table*.xml
│   │   ├── comments/                 # xl/comments*.xml
│   │   ├── metadata/                 # xl/metadata.xml（含强类型 DynamicArrayPropertiesExtension）
│   │   ├── calc-chain/               # xl/calcChain.xml
│   │   ├── doc-props/                # docProps/app.xml & docProps/custom.xml
│   │   ├── external-links/           # xl/externalLinks/externalLink*.xml
│   │   ├── chartsheet/               # xl/chartsheets/sheet*.xml
│   │   ├── persons/                  # xl/persons/person.xml ([MS-XLSX])
│   │   ├── threaded-comments/        # xl/threadedComments/threadedComment*.xml ([MS-XLSX])
│   │   └── drawing/                  # xl/drawings/drawing*.xml（xdr: 宿主，复用 drawingml）
│   └── facade/                       # Facade: 基于 Part Model 内存对象的高层只读门面
│       ├── shared/
│       │   ├── lazy-rel-part.ts      # 单关系可选 Part 通用懒加载缓存辅助
│       │   └── name-match.ts         # 大小写不敏感名称归一化
│       ├── workbook/
│       │   ├── index.ts              # FWorkbook 门面、WorkbookParts、FSheet 联合与 openWorkbook()
│       │   └── rel-loader.ts         # 工作簿级绘图/图表/外部链接关系解析与路径缓存
│       ├── worksheet/
│       │   ├── index.ts              # FWorksheet 门面（kind: 'worksheet'）与 WorksheetParts
│       │   ├── cell.ts               # FCell 轻量只读句柄
│       │   ├── cell-value.ts         # 基于 Cell + SharedStrings 计算语义 value / valueType
│       │   ├── range.ts              # FRange 矩形区域句柄（稠密矩阵与稀疏遍历）
│       │   ├── entities.ts           # WorksheetParts、FHyperlink / FComment / FThreadedComment 与宿主契约
│       │   └── indexes.ts            # 表内实体按需加载与坐标反查索引
│       └── chartsheet.ts             # FChartsheet 门面（kind: 'chartsheet'）与 ChartsheetParts
└── tests/
    ├── unit/                         # 自构造最小 XML / 合成 ZIP 单测
    ├── integration/                  # 基于真 Excel 样张的集成回归测试
    └── fixtures/                     # 脱敏真 Excel 黄金样张与来源清单 README.md
```

## 3. 核心公开契约

逐字段类型定义与枚举值以构建产物 `dist/*.d.ts` 及源码为单一事实源，本文仅沉淀关键契约形态、扩展模式与跨层边界。

### 3.1 通用基元与 `<extLst>` 扩展模式

```ts
export interface XmlPartModel {
    readonly path: string;
    readonly rawPart: Part;
    /** 首次调用时按需解析并缓存该 Part 完整的 `XmlDocument`；后续调用返回同一实例，解析失败不缓存。 */
    xmlDocument(): XmlDocument;
}

export interface CellRange {
    readonly ref: string;
    readonly startRow: number;
    readonly startCol: number;
    readonly endRow: number;
    readonly endCol: number;
}

export interface UnknownExtension {
    readonly type: 'unknown';
    readonly uri: string | undefined;
    readonly node: XmlNode;
}

// 强类型已知扩展 + 未知 XmlNode 回退的判别联合范式（以动态数组元数据为例）
export interface DynamicArrayPropertiesExtension {
    readonly type: 'dynamicArrayProperties';
    readonly uri: string;
    readonly fDynamic: boolean | undefined;
    readonly fCollapsed: boolean | undefined;
}
export type FutureMetadataExtension = DynamicArrayPropertiesExtension | UnknownExtension;
```

### 3.2 Part Model 总览（`src/parts/*` 与复用的下层 Part）

| OOXML Part | 顶层类型 | 访问入口 | 关键建模范围与不变量 |
| --- | --- | --- | --- |
| `xl/workbook.xml` | `WorkbookPart` | `wb.parts.workbook` | `fileVersion`、`workbookPr`、`workbookProtection`、`bookViews`、全部 `<sheets>`（含 chartsheet/dialogsheet）、`externalReferences`、`definedNames`、`calcPr`、`extLst` |
| `xl/sharedStrings.xml` | `SharedStringsPart` | `wb.parts.sharedStrings()` | `count`、`uniqueCount`、完整富文本 `si: RichText[]`（保留 `<r>/<rPr>` 与 `<rPh>/<phoneticPr>`）、`extLst` |
| `xl/styles.xml` | `StylesPart` | `wb.parts.styles()` | `numFmts`、`fonts`、`fills`、`borders`、`cellStyleXfs`、`cellXfs`、`cellStyles`、`dxfs`、`tableStyles`、`colors`、`extLst`（详设见 [styles.md](./styles.md)） |
| `xl/worksheets/sheet*.xml` | `WorksheetPart` | `ws.parts.worksheet` | `sheetPr`、`dimension`、`sheetViews`、`sheetFormatPr`、`cols`、`rows`（稀疏 `Map`）、`sheetProtection`、`protectedRanges`、`autoFilter`、`sortState`、`mergeCells`、`phoneticPr`、`conditionalFormattings`、`dataValidations`、`hyperlinks`、`printOptions`、`pageMargins`、`pageSetup`、`headerFooter`、`rowBreaks`/`colBreaks`、`ignoredErrors`、关系引用（`drawing`/`legacyDrawing*`/`picture`/`tableParts`）、`extLst` |
| `xl/tables/table*.xml` | `TablePart` | `ws.parts.tables()` | 表格属性、`autoFilter`、`sortState`、`tableColumns`（含公式与 `xmlColumnPr`）、`tableStyleInfo`、`extLst` |
| `xl/comments*.xml` | `CommentsPart` | `ws.parts.comments()` | `authors`、`commentList`（单格 `ref`、`authorId` 越界校验、富文本 `text: RichText`）、`extLst` |
| `xl/metadata.xml` | `MetadataPart` | `wb.parts.metadata()` | `metadataTypes`、`metadataStrings`、`futureMetadata`（`bk.extLst` 强类型识别 `DynamicArrayPropertiesExtension`）、`cellMetadata`、`valueMetadata`、`extLst` |
| `xl/calcChain.xml` | `CalcChainPart` | `wb.parts.calcChain()` | 至少 1 条 `<c>`（`r`/`ref` 遵循 Strict/Transitional 规则，`i` 不做前项继承推断）、`extLst` |
| `docProps/core.xml` | `CoreProperties` | `wb.parts.coreProperties()` | 由 `@ooxml-inspector/opc` 解析，遵循 ECMA-376 Part 2 §11（无 `<extLst>`） |
| `docProps/app.xml` | `ExtendedPropertiesPart` | `wb.parts.extendedProperties()` | 全部标准标量属性、`HeadingPairs` 与 `TitlesOfParts` 变体向量（无 `<extLst>`） |
| `docProps/custom.xml` | `CustomPropertiesPart` | `wb.parts.customProperties()` | `fmtid`/`pid`（≥ 2 且组合唯一）与全量 `vt:*` 变体值（无 `<extLst>`） |
| `xl/externalLinks/externalLink*.xml` | `ExternalLinkPart` | `wb.parts.externalLinks()` | `externalBook` / `ddeLink` / `oleLink` 互斥主体与缓存数据、`extLst` |
| `xl/chartsheets/sheet*.xml` | `ChartsheetPart` | `cs.parts.chartsheet` | `sheetPr`、`sheetViews`（必填）、`sheetProtection`、`pageMargins`、`pageSetup`、`headerFooter`、`drawing`（必填）、Transitional 旧式引用、`extLst` |
| `xl/persons/person.xml` | `PersonsPart` | `wb.parts.persons()` | `[MS-XLSX]` `persons`（`id` GUID 唯一）、`extLst` |
| `xl/threadedComments/threadedComment*.xml` | `ThreadedCommentsPart` | `ws.parts.threadedComments()` | `[MS-XLSX]` `threadedComments`（含 `mentions` 范围校验）、`extLst` |
| `xl/drawings/drawing*.xml` | `DrawingPart` | `ws.parts.drawing()` / `cs.parts.drawing()` | `xdr:` 3 类锚点与 5 类对象，内部 `a:` 视觉与文本子树委托 `@ooxml-inspector/drawingml`（`CT_Drawing` 规范无 `<extLst>`） |
| `xl/theme/theme*.xml` | `ThemePart` | `wb.parts.theme()` | 由 `@ooxml-inspector/drawingml` 解析并重导出类型，含 `extLst`（详设见 [../drawingml.md](../drawingml.md)） |
| `xl/charts/chart*.xml` | `ChartPart` | `ws.parts.charts()` / `cs.parts.charts()` | 由 `@ooxml-inspector/drawingml` 解析并重导出类型，含 `extLst`（详设见 [../drawingml.md](../drawingml.md)） |

纯函数辅助：`richTextToPlainText(rt: RichText): string`、`drawingTextBodyToPlainText(textBody: DrawingTextBody): string`、`resolveCellValue(cell, sharedStrings?, partPath?): ResolvedCellValue`。

### 3.3 Facade 核心契约（`src/facade/*`）

```ts
export type OpenWorkbookOptions = OpenPackageOptions;
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook;

export type CellValueType = 'empty' | 'number' | 'string' | 'boolean' | 'error';
export type CellValue = number | string | boolean | null;
export interface ResolvedCellValue {
    readonly value: CellValue;
    readonly valueType: CellValueType;
}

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
    readonly sheet?: string | FSheet;
    readonly localOnly?: boolean;
}
export interface WorkbookTableMatch {
    readonly worksheet: FWorksheet;
    readonly table: TablePart;
}

export interface WorkbookParts {
    readonly workbook: WorkbookPart;
    sharedStrings(): SharedStringsPart | undefined;
    styles(): StylesPart | undefined;
    theme(): ThemePart | undefined;
    metadata(): MetadataPart | undefined;
    calcChain(): CalcChainPart | undefined;
    coreProperties(): CoreProperties | undefined;
    extendedProperties(): ExtendedPropertiesPart | undefined;
    customProperties(): CustomPropertiesPart | undefined;
    externalLinks(): readonly ExternalLinkPart[];
    persons(): PersonsPart | undefined;
}

export interface WorksheetParts {
    readonly worksheet: WorksheetPart;
    tables(): readonly TablePart[];
    comments(): CommentsPart | undefined;
    threadedComments(): ThreadedCommentsPart | undefined;
    drawing(): DrawingPart | undefined;
    charts(): readonly ChartPart[];
}

export interface ChartsheetParts {
    readonly chartsheet: ChartsheetPart;
    drawing(): DrawingPart;
    charts(): readonly ChartPart[];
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
    xmlDocument(): XmlDocument;

    // 全页签视图与按类型过滤投影（按名查找均大小写不敏感）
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

    // 工作簿级跨表查找与语义辅助
    definedName(name: string, options?: WorkbookDefinedNameOptions): DefinedName | undefined;
    definedNames(options?: WorkbookDefinedNameOptions): readonly DefinedName[];
    table(name: string): WorkbookTableMatch | undefined;
    tables(): readonly WorkbookTableMatch[];
    person(id: string): Person | undefined;
    sharedStrings(): readonly string[];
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
    row(rowNumber: number): Row | undefined;
    col(col: number | string): Col | undefined;
    tables(): readonly TablePart[];
    table(name: string): TablePart | undefined;
    hyperlinks(): readonly FHyperlink[];
    comments(): readonly FComment[];
    threadedComments(): readonly FThreadedComment[];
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
    readonly formula: string | undefined;
    readonly richText: RichText | undefined;

    mergedRange(): FRange | undefined;
    hyperlink(): FHyperlink | undefined;
    comment(): FComment | undefined;
    threadedComments(): readonly FThreadedComment[];
    table(): TablePart | undefined;
    dataValidations(): readonly DataValidation[];
    conditionalFormattings(): readonly ConditionalFormatting[];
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

    xmlDocument(): XmlDocument;
}
```

表内语义实体接口 `FHyperlink`、`FComment`、`FThreadedComment`、`FThreadedCommentMention` 均提供跨 Part 解引用后的语义字段与 `.partModel` 下钻。

### 3.4 各 Part 的按需加载策略

| Part | 加载时机 | 缓存方式 |
| --- | --- | --- |
| `workbook.xml` | `openWorkbook()` 时流式解析 | `wb.parts.workbook` 持有；`xmlDocument()` 按需懒解析缓存 |
| `sharedStrings.xml` | 首次调用 `wb.parts.sharedStrings()`、`wb.sharedStrings()` 或访问 `t="s"` 单元格的 `FCell.value` / `FCell.valueType` / `FCell.richText` 时流式解析 | `FWorkbook` 内缓存；无 `sharedStrings` 关系时返回 `undefined` |
| `styles.xml` | 首次调用 `wb.parts.styles()` 时流式解析 | `FWorkbook` 内缓存；无 `styles` 关系时返回 `undefined`（失败不缓存） |
| `worksheets/sheet*.xml` | 首次通过 `wb.worksheet*()` / `wb.sheet*()` / `wb.activeSheet()` / `wb.table*()` 访问该表时一次性流式解析 | `FWorkbook` 内按 `tabIndex` 缓存 `FWorksheet`，按路径复用 `WorksheetPart`；`ws.xmlDocument()` 按需懒解析缓存 |
| `chartsheets/sheet*.xml` | 首次通过 `wb.chartsheet*()` / `wb.sheet*()` / `wb.activeSheet()` 访问该表时一次性流式解析 | `FWorkbook` 内按 `tabIndex` 缓存 `FChartsheet`，按路径复用 `ChartsheetPart`；`cs.xmlDocument()` 按需懒解析缓存 |
| `tables/table*.xml` | 首次调用 `ws.parts.tables()`、`ws.tables()` / `ws.table()`、`FCell.table()` 或 `wb.table*()` 时按 `<tableParts>` 顺序流式解析 | `FWorksheet` 与 `FWorkbook` 内缓存 |
| `comments*.xml` | 首次调用 `ws.parts.comments()`、`ws.comments()` 或 `FCell.comment()` 时流式解析 | `FWorksheet` 内缓存；无 `comments` 关系时返回 `undefined` |
| `metadata.xml` | 首次调用 `wb.parts.metadata()` 时流式解析 | `FWorkbook` 内缓存；无 `sheetMetadata` 关系时返回 `undefined` |
| `calcChain.xml` | 首次调用 `wb.parts.calcChain()` 时流式解析 | `FWorkbook` 内缓存；无 `calcChain` 关系时返回 `undefined` |
| `docProps/core.xml` | 首次调用 `wb.parts.coreProperties()` 或 `rawPackage.coreProperties()` 时流式解析 | `Package` 内缓存；无 `core-properties` 关系时返回 `undefined` |
| `docProps/app.xml` | 首次调用 `wb.parts.extendedProperties()` 时流式解析 | `FWorkbook` 内缓存；无 `extended-properties` 关系时返回 `undefined` |
| `docProps/custom.xml` | 首次调用 `wb.parts.customProperties()` 时流式解析 | `FWorkbook` 内缓存；无 `custom-properties` 关系时返回 `undefined` |
| `externalLinks/externalLink*.xml` | 首次调用 `wb.parts.externalLinks()` 时按 `<externalReferences>` 顺序流式解析 | `FWorkbook` 内缓存；无外部引用时返回 `[]` |
| `persons/person.xml` | 首次调用 `wb.parts.persons()`、`wb.person(id)` 或解引用线程批注作者/`@mention` 时流式解析 | `FWorkbook` 内缓存；无 `person` 关系时返回 `undefined` |
| `threadedComments/threadedComment*.xml` | 首次调用 `ws.parts.threadedComments()`、`ws.threadedComments()` 或 `FCell.threadedComments()` 时流式解析 | `FWorksheet` 内缓存；无 `threadedComment` 关系时返回 `undefined` |
| `theme/theme*.xml` | 首次调用 `wb.parts.theme()` 时流式解析（由 `@ooxml-inspector/drawingml` 提供） | `FWorkbook` 内缓存；无 `theme` 关系时返回 `undefined` |
| `drawings/drawing*.xml` | 首次调用 `ws.parts.drawing()` 或 `cs.parts.drawing()` 时流式解析 | `FWorksheet` / `FChartsheet` 与 `FWorkbook` 按路径缓存；`FWorksheet` 无 `<drawing>` 引用时返回 `undefined` |
| `charts/chart*.xml` | 首次调用 `ws.parts.charts()` 或 `cs.parts.charts()` 时流式解析（由 `@ooxml-inspector/drawingml` 提供） | `FWorkbook` 按路径缓存、`FWorksheet` / `FChartsheet` 内缓存列表；无绘图或无图表时返回 `[]` |

## 4. 错误边界（`XlsxError` 与下层错误透出）

- 底层 ZIP/OPC 错误（`OpcError`）、XML 语法/UTF-8 错误（`XmlError`）以及 `wb.parts.theme()`（`INVALID_THEME`）与 `ws.parts.charts()` / `cs.parts.charts()`（`INVALID_CHART`）触发的 `DrawingMlError` 原样透出（`DrawingMlError` 由本包重导出）。
- `ws.parts.drawing()` / `cs.parts.drawing()` 内部遇到 `DrawingMlError` 时，统一包装为 `XlsxError('INVALID_DRAWING', ..., { path, cause })`。
- SpreadsheetML 领域结构与 Facade 参数错误抛出 `XlsxError`：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `INVALID_WORKBOOK` | `workbook.xml` 根节点、`<sheet>` 必填属性或枚举值不合法，或向 `definedName()`/`definedNames()` 传入不属于当前工作簿的 `FSheet` 实例 |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的 worksheet Part 不存在 |
| `INVALID_SHARED_STRINGS` | `sharedStrings` 关系存在但目标 Part 缺失，或根节点不是 `<sst>` |
| `INVALID_SHARED_STRING_INDEX` | Facade 解引用 `t="s"`（`value`/`valueType`/`richText`）时索引非合法非负整数、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_WORKSHEET` | 工作表 XML 根节点不是 `<worksheet>`，表级/行列/单元格标准属性缺失必填项或格式非法，或 `<hyperlink r:id>` 关系缺失/类型非 `hyperlink` |
| `INVALID_CELL_REF` | `<row r>`、`<c r>`、`<dimension ref>`、`<mergeCell ref>` 或 Facade 坐标/范围调用（`ws.cell()` / `ws.range()` / `ws.row()` / `ws.col()` / `range.contains()`）传入非法坐标或起止倒置范围 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、类型枚举或公式属性不合法 |
| `INVALID_STYLES` | `styles` 关系目标 Part 缺失、`styles.xml` 根节点不是 `<styleSheet>`，或样式记录节点缺失必填项/格式非法 |
| `INVALID_TABLE` | `<tablePart r:id>` 关系/目标 Part 缺失、`table*.xml` 根节点不是 `<table>`，或表格定义缺失必填项、子元素乱序或属性非法 |
| `INVALID_COMMENTS` | `comments` 关系多于一个、目标 Part 缺失、`comments*.xml` 根节点不是 `<comments>`，或缺少 `<authors>`/`<commentList>`/`<text>` 或属性非法 |
| `INVALID_METADATA` | `sheetMetadata` 关系多于一个、目标 Part 缺失、`metadata.xml` 根节点不是 `<metadata>`，或子区块乱序、缺失必填项或已知扩展载荷非法 |
| `INVALID_CALC_CHAIN` | `calcChain` 关系多于一个、目标 Part 缺失、`calcChain.xml` 根节点不是 `<calcChain>`，或为空、子元素乱序或属性非法 |
| `INVALID_EXTENDED_PROPERTIES` | `extended-properties` 关系多于一个、目标 Part 缺失、`docProps/app.xml` 根节点不是 `<Properties>`，或重复/未知子元素、变体向量或标量值非法 |
| `INVALID_CUSTOM_PROPERTIES` | `custom-properties` 关系多于一个、目标 Part 缺失、`docProps/custom.xml` 根节点不是 `<Properties>`，或 `<property>` 缺失必填项、`pid < 2`、重复 `(fmtid, pid)` 或变体值非法 |
| `INVALID_EXTERNAL_LINK` | `<externalReference r:id>` 关系/目标 Part 缺失或类型不是 `externalLink`、`externalLink*.xml` 根节点不是 `<externalLink>`，或子区块冲突/乱序、必填属性缺失或属性非法 |
| `INVALID_CHARTSHEET` | `<sheet r:id>` 对应的 `chartsheet` 目标 Part 缺失、`chartsheets/sheet*.xml` 根节点不是 `<chartsheet>`，或缺少 `<sheetViews>`/`<drawing>`、子元素乱序、Strict 含旧式元素/属性或属性非法 |
| `INVALID_THREADED_COMMENTS` | `threadedComment` 关系多于一个、目标 Part 缺失、`threadedComment*.xml` 根节点不是 `<ThreadedComments>`，或子元素乱序、GUID/时间/布尔非法或 mention 范围越界 |
| `INVALID_PERSONS` | `person` 关系多于一个、目标 Part 缺失、`person.xml` 根节点不是 `<personList>`，或缺失 `displayName`/`id`、重复 `id` 或 GUID 非法 |
| `INVALID_DRAWING` | `<drawing r:id>` 关系/目标 Part 缺失或类型不是 `drawing`、`drawing*.xml` 根节点不是 `<xdr:wsDr>`，或锚点/对象结构与内嵌 DrawingML 校验失败 |

## 5. 解析规则实测依据索引

每条 OOXML / Excel 行为规则的规范条款与真实 Microsoft Excel 实测结论独立沉淀在 `docs/research/xlsx/`（与代码设计解耦）：

1. [workbook.md](../../research/xlsx/workbook.md)：工作簿定位、Strict/Transitional 命名空间与关系 URI、`<sheets>` 顺序与 `chartsheet` 过滤、`state` 枚举、`date1904`；
2. [shared-strings.md](../../research/xlsx/shared-strings.md)：`sharedStrings.xml` 可选性、`<t>`/`<r><t>` 拼接、`<rPh>` 排除与 `ST_Xstring`（`_xHHHH_`）解码；
3. [worksheet/cells.md](../../research/xlsx/worksheet/cells.md)：`<sheetData>` 稀疏结构、标准单元格 `t` 类型（`n`/`s`/`inlineStr`/`str`/`b`/`e`/`d`）与样式索引 `s`；
4. [worksheet/formulas.md](../../research/xlsx/worksheet/formulas.md)：公式 `<f>` 类型枚举、共享公式主/从格、多格数组公式及缓存 `<v>`；
5. [worksheet/dimension.md](../../research/xlsx/worksheet/dimension.md)：`<dimension ref>` 的可选性、单格与矩形范围写法、与 `<sheetData>` 失配时的保真语义；
6. [worksheet/merge-cells.md](../../research/xlsx/worksheet/merge-cells.md)：`<mergeCells>` / `<mergeCell ref>` 顺序、省略/失配 `count` 处理；
7. [worksheet/sheet-format-pr.md](../../research/xlsx/worksheet/sheet-format-pr.md)：`<sheetFormatPr>` 默认行高/列宽、`zeroHeight` 与大纲最大层级；
8. [worksheet/cols.md](../../research/xlsx/worksheet/cols.md)：多 `<cols>` 块、`<col min/max>` 区间、列宽与列级属性；
9. [worksheet/rows.md](../../research/xlsx/worksheet/rows.md)：`<row>` 行高与 `customHeight` 交互、隐藏、整行样式与无单元格空行；
10. [styles/overview.md](../../research/xlsx/styles/overview.md)、[num-fmts.md](../../research/xlsx/styles/num-fmts.md)、[colors.md](../../research/xlsx/styles/colors.md)、[fonts.md](../../research/xlsx/styles/fonts.md)、[fills.md](../../research/xlsx/styles/fills.md)、[borders.md](../../research/xlsx/styles/borders.md)、[xfs.md](../../research/xlsx/styles/xfs.md)、[dxfs-table-styles.md](../../research/xlsx/styles/dxfs-table-styles.md)：`styles.xml`（`<styleSheet>`）全部 10 个子区块规范条款与真 Excel 实测记录；
11. [defined-names.md](../../research/xlsx/defined-names.md)：`<definedNames>` / `<definedName>` 工作簿级与表级局部命名定义；
12. [worksheet/views-and-page.md](../../research/xlsx/worksheet/views-and-page.md)：`<sheetPr>`、`<sheetViews>`（冻结/拆分窗格与选区）、`<pageMargins>` 与 `<pageSetup>`；
13. [worksheet/hyperlinks-dv-tables.md](../../research/xlsx/worksheet/hyperlinks-dv-tables.md)：`<hyperlinks>`、`<dataValidations>` 与 `<tableParts>`；
14. [worksheet/auto-filter-cf.md](../../research/xlsx/worksheet/auto-filter-cf.md)：`<autoFilter>`（列筛选与 `<sortState>`）与 `<conditionalFormatting>`（`<cfRule>`、色阶、数据条与图标集）；
15. [table.md](../../research/xlsx/table.md)：`xl/tables/table*.xml`（`<table>`、`<tableColumns>` 与 `<tableStyleInfo>`）；
16. [comments.md](../../research/xlsx/comments.md)：`xl/comments*.xml`（`<authors>`、`<commentList>` 与富文本 `<text>`）；
17. [worksheet/protection-and-header-footer.md](../../research/xlsx/worksheet/protection-and-header-footer.md)：`<bookViews>`、`<calcPr>`、`<sheetProtection>` 与 `<headerFooter>`；
18. [worksheet/extra-blocks.md](../../research/xlsx/worksheet/extra-blocks.md)：`<protectedRanges>`、顶层 `<sortState>`、`<phoneticPr>`、`<printOptions>`、`<rowBreaks>`/`<colBreaks>`、`<ignoredErrors>` 及 `<drawing>`/`<legacyDrawing>`/`<legacyDrawingHF>`/`<picture>`；
19. [metadata.md](../../research/xlsx/metadata.md)：`xl/metadata.xml`（`XLDAPR` 动态数组元数据、`metadataTypes`、`metadataStrings`、`futureMetadata`、`cellMetadata` 与 `valueMetadata`）；
20. [calc-chain.md](../../research/xlsx/calc-chain.md)：`xl/calcChain.xml`（`<calcChain>` 与 `<c>` 标志位）；
21. [doc-props.md](../../research/xlsx/doc-props.md)：`docProps/app.xml`（`ExtendedPropertiesPart`）与 `docProps/custom.xml`（`CustomPropertiesPart` / `vt:*`）；
22. [external-links.md](../../research/xlsx/external-links.md)：`xl/externalLinks/externalLink*.xml`（`<externalBook>`、`<ddeLink>`、`<oleLink>` 及 Excel 365 `xxl21:alternateUrls`）；
23. [chartsheet.md](../../research/xlsx/chartsheet.md)：`xl/chartsheets/sheet*.xml`（`ChartsheetPart`、`<sheetViews>`、`<sheetProtection>`、`<pageSetup>` 与 `<drawing>`）；
24. [threaded-comments.md](../../research/xlsx/threaded-comments.md)：`[MS-XLSX]` `xl/threadedComments/threadedComment*.xml` 与 `xl/persons/person.xml`（含真 Excel `tc={GUID}` 配对与 `PeoplePicker` 提及人员机制）；
25. [drawing.md](../../research/xlsx/drawing.md)：`xl/drawings/drawing*.xml`（`xdr:wsDr` 锚点、形状、图片、图表框架与 `a:` 视觉属性）；
26. [theme.md](../../research/drawingml/theme.md) 与 [chart.md](../../research/drawingml/chart.md)：DrawingML `xl/theme/theme*.xml`（`a:theme`）与 `xl/charts/chart*.xml`（`c:chartSpace`）。

## 6. 增量扩展约定

新增工作簿/工作表特性（如数据透视表、新 `[MS-XLSX]` `<extLst>` 强类型扩展或 Style Facade）时，遵循以下单向扩展路径：

1. **先双源调研**：按 `verify-ooxml-rule` 核对 ECMA-376 / `[MS-XLSX]` 条款并用真实 Excel 样张实测，客观事实独立落盘到 `docs/research/xlsx/`。
2. **公开命名先 review**：按 OOXML 原名拟定 Part Model 类型或按 `F*` 体系拟定 Facade 契约，经维护者确认后再编码。
3. **1:1 流式落地与回归**：在 `src/parts/` 通过 `XmlReader` 逐块实现 Part Model，在 `src/facade/` 按需叠加跨 Part 语义能力，补齐单测、脱敏真 Excel 集成测试与中英双语 README。
