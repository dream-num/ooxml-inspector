# `@ooxml-inspector/xlsx` 模块总体设计

`@ooxml-inspector/xlsx` 是面向程序化读取、单元测试、评测系统与导出检查的 Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口包。包内部组合 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml`，以流式解析直出纯数据模型、Part 级按需 `xmlDocument()` 以及忠实 Part 模型与 Facade 分离为组织架构。

- 整体架构：[../architecture.md](../architecture.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- 样式表 Part 设计：[styles.md](./styles.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 Excel 实测档案：`docs/research/xlsx/`（客观事实与代码设计解耦）

## 1. 三层检查视图与代码组织：Facade、Part Model 与 XML Tree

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
每个 SpreadsheetML XML Part 对应一个自治子目录，使用 `@ooxml-inspector/xml` 的 `readXmlBytes` / `XmlReader` 以“顶层遍历 + 子模块函数委托”单遍流式解析为 **1:1 忠实于 ECMA-376 Part 1 的纯只读数据对象**：

1. **零跨 Part 耦合**：解析 `worksheet` 时不依赖 `sharedStrings`、`styles` 或 `theme`；每个 Part 解析器仅读取自身 XML 字节流，产出独立纯数据。
2. **零信息丢失的省略约定**：
   - 所有 ECMA-376 XSD `use="optional"` 的标量属性与单个可选子元素，在 XML 省略时一律保留为 `undefined`（无损区分“未声明”与“显式写入 `0`/`false`/`none`”）；
   - 仅 XSD `use="required"` 的必填项为非可选类型；
   - 集合容器元素（如 `<cols>`、`<mergeCells>`、`<numFmts>`、`<fonts>`、`<cellXfs>` 等）在 XML 省略或为空时统一返回空数组 `[]`（不对空集合容器抛错）。
3. **子节点保持纯数据，仅未建模扩展回退 `XmlNode`**：`Col`、`Row`、`Cell`、`CellFormula` 等已建模子元素对象均为纯只读数据，不持有 `XmlNode` 引用，可直接深度比对与序列化；对于 Part 级 `<extLst>`（及 `FutureMetadata` / `FutureMetadataBlock`），已建模扩展以强类型判别联合分支返回并严格校验载荷（如 `DynamicArrayPropertiesExtension`），未建模扩展通过 `XmlReader.readNode()` 无损保留为 `UnknownExtension`（`{ type: 'unknown', uri, node: XmlNode }`，经 `XmlNode.toJSON()` 保证 `JSON.stringify` 无循环引用）。尽管 `sml.xsd` `CT_Extension` 默认 `<xsd:any>` 基数为 `1..1`，真实 Excel 会在同类扩展容器中写出零子元素的自闭合 `<ext uri="..."/>`，因此刻意不对未知 `<ext>` 强校验子元素个数，避免拒收真实工作簿。
4. **统一 Part 级按需 XML Tree（`xmlDocument()`）**：每个 Part 级顶层对象（`WorkbookPart`、`SharedStringsPart`、`StylesPart`、`WorksheetPart`、`TablePart`、`CommentsPart` 等）实现 `XmlPartModel`，持有 `path`、`rawPart`，内部保存私有字节快照；首次调用 `xmlDocument()` 时按需解析完整 `XmlDocument` 并缓存，解析失败不缓存。
5. **命名贴近 OOXML**：Part Model 子对象字段直接采用 OOXML 原名（如 `<c>` 的 `t`/`s`/`cm`/`vm`/`ph`/`v`/`is`/`f`，`<row>` 的 `ht`/`s`/`spans`，`<col>` 的 `style`），不人为重命名。

### Facade：高层语义门面（`src/facade/*`）
所有跨 Part 关联、默认值补全、继承层叠与便捷读取一律作为建立在 Part Model 纯数据内存对象之上的**高层只读 Facade**，仅做内存编排与查询，不重复触碰 ZIP 或 XML：

- **按需轻量句柄与单一 Part Model 底层**：底层流式解析仅产出纯数据 `Cell`（保留在 `WorksheetPart.rows` 中，零跨 Part 耦合）。Facade 层按需创建轻量只读句柄 `FCell` / `FRange`（以及 `FHyperlink`、`FComment`、`FThreadedComment`），提供语义值（`value` / `valueType`）、公式、富文本与跨 Part / 区域反查，通过 `.partModel` 下钻到 1:1 OOXML 对象；即使 XML 中不存在 `<c>`（`exists === false`），只读句柄仍可正常查询合并区域、超链接、批注、数据验证与条件格式，且绝不污染 `usedRange()` 或 `iterCells()`。
- **全页签视图与过滤投影分离**：Facade 实体统一采用 `F*` 前缀命名（与 1:1 OOXML Part Model 清晰区分）。`FWorkbook` 统一建模 `FWorksheet`（`kind: 'worksheet'`）与 `FChartsheet`（`kind: 'chartsheet'`），并以判别联合 `type FSheet = FWorksheet | FChartsheet` 表达全 `<sheets>` 页签视图（`tabs`、`sheets()`、`sheet()`、`sheetAt()`、`activeSheet()`），其 0-based `tabIndex` 与 OOXML `activeTab` / `localSheetId` 严格同坐标系；同时提供显式过滤投影 `worksheets()` / `worksheet()` / `worksheetAt()` / `worksheetNames` 与 `chartsheets()` / `chartsheet()` / `chartsheetAt()` / `chartsheetNames`，所有按名查找统一大小写不敏感。
- **三层入口显式对称**：`wb.parts`、`ws.parts`、`cs.parts` 统一收拢各层级 1:1 OOXML Part Model 的按需懒加载入口；元素级句柄统一经 `.partModel` 下钻；XML Tree 与 OPC 容器通过 `xmlDocument()`、`rawPart`、`rawPackage` 访问。
- **坐标 fail-fast 与稀疏安全**：`ws.cell()` / `ws.range()` / `ws.row()` / `ws.col()` / `range.contains()` 对非法坐标或倒置范围一律抛出 `XlsxError('INVALID_CELL_REF')`；`ws.iterCells()` 与 `range.iterCells()` 仅遍历 `<sheetData>` 中实际存在的 `<c>`，避免大范围查询 OOM。

## 2. 目录布局

```text
packages/xlsx/
├── src/
│   ├── index.ts                      # 最小 @public 导出面
│   ├── errors.ts                     # XlsxError 与错误码
│   ├── common/
│   │   ├── namespace.ts              # Strict/Transitional 命名空间与关系 URI 匹配
│   │   ├── cell-ref.ts               # A1 坐标与 ST_Ref 区域解析与格式化
│   │   ├── text.ts                   # ST_Xstring 单趟解码
│   │   ├── xml-attr.ts               # 严格 xsd:unsignedInt / xsd:int / xsd:double / xsd:boolean 解析
│   │   └── part-base.ts              # XmlPartModel 与私有字节快照懒解析 xmlDocument()
│   ├── parts/                        # Part Model: 各 OOXML Part 的 1:1 流式忠实解析
│   │   ├── shared/                   # 跨 Part 共享流式子模型（RichText / CT_Rst / PhoneticPr / UnknownExtension & readExtLst）
│   │   ├── workbook/                 # workbook.xml (<fileVersion>, <workbookPr>, <workbookProtection>, <bookViews>, <sheets>, <externalReferences>, <definedNames>, <calcPr>)
│   │   ├── shared-strings/           # sharedStrings.xml (<sst>, <si>, 跳过 <rPh>)
│   │   ├── styles/                   # styles.xml (<numFmts>, <fonts>, <fills>, <borders>, <cellStyleXfs>, <cellXfs>, <cellStyles>, <dxfs>, <tableStyles>, <colors>)
│   │   ├── worksheet/                # worksheets/sheet*.xml (1:1 子模块委托解析)
│   │   │   ├── index.ts              # <worksheet> 单遍流式分发
│   │   │   ├── sheet-pr.ts           # <sheetPr> (<tabColor>, <outlinePr>, <pageSetUpPr>)
│   │   │   ├── dimension.ts          # <dimension>
│   │   │   ├── sheet-views.ts        # <sheetViews> / <sheetView> / <pane> / <selection>
│   │   │   ├── sheet-format-pr.ts    # <sheetFormatPr>
│   │   │   ├── cols.ts               # <cols> / <col>
│   │   │   ├── sheet-data.ts         # <sheetData> / <row> / <c> / <f> / <v> / <is>
│   │   │   ├── sheet-protection.ts   # <sheetProtection>
│   │   │   ├── protected-ranges.ts   # <protectedRanges> / <protectedRange>
│   │   │   ├── auto-filter.ts        # <autoFilter> / <filterColumn> / <sortState>
│   │   │   ├── merge-cells.ts        # <mergeCells> / <mergeCell>
│   │   │   ├── conditional-formatting.ts # <conditionalFormatting> / <cfRule>
│   │   │   ├── data-validations.ts   # <dataValidations> / <dataValidation>
│   │   │   ├── hyperlinks.ts         # <hyperlinks> / <hyperlink>
│   │   │   ├── print-options.ts      # <printOptions>
│   │   │   ├── page-setup.ts         # <pageMargins> / <pageSetup>
│   │   │   ├── header-footer.ts      # <headerFooter>
│   │   │   ├── page-breaks.ts        # <rowBreaks> / <colBreaks> / <brk>
│   │   │   ├── ignored-errors.ts     # <ignoredErrors> / <ignoredError>
│   │   │   └── table-parts.ts        # <tableParts> / <tablePart>
│   │   ├── table/                    # tables/table*.xml (<table>, <tableColumns>, <tableStyleInfo>)
│   │   ├── comments/                 # comments*.xml (<authors>, <commentList>, <comment>)
│   │   ├── metadata/                 # metadata.xml (<metadataTypes>, <metadataStrings>, <futureMetadata>, <cellMetadata>, <valueMetadata>)
│   │   ├── calc-chain/               # calcChain.xml (<calcChain>, <c>)
│   │   ├── doc-props/                # docProps/app.xml & docProps/custom.xml (ExtendedPropertiesPart, CustomPropertiesPart, vt:*)
│   │   ├── external-links/           # externalLinks/externalLink*.xml (<externalBook>, <ddeLink>, <oleLink>)
│   │   ├── chartsheet/               # chartsheets/sheet*.xml (<chartsheet>, <sheetPr>, <sheetViews>, <sheetProtection>, <pageSetup>, <drawing>)
│   │   ├── persons/                  # persons/person.xml ([MS-XLSX] <personList>, <person>)
│   │   ├── threaded-comments/        # threadedComments/threadedComment*.xml ([MS-XLSX] <ThreadedComments>, <threadedComment>, <mentions>)
│   │   └── drawing/                  # drawings/drawing*.xml (xdr:wsDr, twoCellAnchor/oneCellAnchor/absoluteAnchor, sp/pic/cxnSp/graphicFrame/grpSp)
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

## 3. 公开 API 契约

### 3.1 通用 Part 契约与基础类型

```ts
/** @public */
export interface XmlPartModel {
    readonly path: string;
    readonly rawPart: Part;
    /** 首次调用时按需解析并缓存该 Part 完整的 `XmlDocument`；后续调用返回同一实例，解析失败不缓存。 */
    xmlDocument(): XmlDocument;
}

/** @public */
export interface CellRange {
    readonly ref: string;
    readonly startRow: number;
    readonly startCol: number;
    readonly endRow: number;
    readonly endCol: number;
}
```

### 3.2 Part Model：`parts/` 忠实模型

```ts
/** @public */
export type SheetState = 'visible' | 'hidden' | 'veryHidden';

/** @public */
export type WorkbookObjects = 'all' | 'placeholders' | 'none';

/** @public */
export type UpdateLinks = 'userSet' | 'never' | 'always';

/** @public */
export interface FileVersion {
    readonly appName: string | undefined;
    readonly lastEdited: string | undefined;
    readonly lowestEdited: string | undefined;
    readonly rupBuild: string | undefined;
    readonly codeName: string | undefined;
}

/** @public */
export interface WorkbookPr {
    readonly date1904: boolean | undefined;
    readonly showObjects: WorkbookObjects | undefined;
    readonly showBorderUnselectedTables: boolean | undefined;
    readonly filterPrivacy: boolean | undefined;
    readonly promptedSolutions: boolean | undefined;
    readonly showInkAnnotation: boolean | undefined;
    readonly backupFile: boolean | undefined;
    readonly saveExternalLinkValues: boolean | undefined;
    readonly updateLinks: UpdateLinks | undefined;
    readonly codeName: string | undefined;
    readonly hidePivotFieldList: boolean | undefined;
    readonly showPivotChartFilter: boolean | undefined;
    readonly allowRefreshQuery: boolean | undefined;
    readonly publishItems: boolean | undefined;
    readonly checkCompatibility: boolean | undefined;
    readonly autoCompressPictures: boolean | undefined;
    readonly refreshAllConnections: boolean | undefined;
    readonly defaultThemeVersion: number | undefined;
}

/** @public */
export interface WorkbookProtection {
    readonly workbookPassword: string | undefined;
    readonly workbookPasswordCharacterSet: string | undefined;
    readonly revisionsPassword: string | undefined;
    readonly revisionsPasswordCharacterSet: string | undefined;
    readonly lockStructure: boolean | undefined;
    readonly lockWindows: boolean | undefined;
    readonly lockRevision: boolean | undefined;
    readonly revisionsAlgorithmName: string | undefined;
    readonly revisionsHashValue: string | undefined;
    readonly revisionsSaltValue: string | undefined;
    readonly revisionsSpinCount: number | undefined;
    readonly workbookAlgorithmName: string | undefined;
    readonly workbookHashValue: string | undefined;
    readonly workbookSaltValue: string | undefined;
    readonly workbookSpinCount: number | undefined;
}

/** @public */
export interface ExternalReferenceRef {
    readonly rId: string;
}

/** @public */
export interface WorkbookSheetRef {
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState | undefined;
    readonly rId: string;
}

/** @public */
export interface DefinedName {
    readonly name: string;
    readonly text: string;
    readonly comment: string | undefined;
    readonly customMenu: string | undefined;
    readonly description: string | undefined;
    readonly help: string | undefined;
    readonly statusBar: string | undefined;
    readonly localSheetId: number | undefined;
    readonly hidden: boolean | undefined;
    readonly function: boolean | undefined;
    readonly vbProcedure: boolean | undefined;
    readonly xlm: boolean | undefined;
    readonly functionGroupId: number | undefined;
    readonly shortcutKey: string | undefined;
    readonly publishToServer: boolean | undefined;
    readonly workbookParameter: boolean | undefined;
}

/** @public */
export type WorkbookVisibility = 'visible' | 'hidden' | 'veryHidden';

/** @public */
export interface WorkbookView {
    readonly visibility: WorkbookVisibility | undefined;
    readonly minimized: boolean | undefined;
    readonly showHorizontalScroll: boolean | undefined;
    readonly showVerticalScroll: boolean | undefined;
    readonly showSheetTabs: boolean | undefined;
    readonly xWindow: number | undefined;
    readonly yWindow: number | undefined;
    readonly windowWidth: number | undefined;
    readonly windowHeight: number | undefined;
    readonly tabRatio: number | undefined;
    readonly firstSheet: number | undefined;
    readonly activeTab: number | undefined;
    readonly autoFilterDateGrouping: boolean | undefined;
}

/** @public */
export type CalcMode = 'manual' | 'auto' | 'autoNoTable';

/** @public */
export type RefMode = 'A1' | 'R1C1';

/** @public */
export interface CalcPr {
    readonly calcId: number | undefined;
    readonly calcMode: CalcMode | undefined;
    readonly fullCalcOnLoad: boolean | undefined;
    readonly refMode: RefMode | undefined;
    readonly iterate: boolean | undefined;
    readonly iterateCount: number | undefined;
    readonly iterateDelta: number | undefined;
    readonly fullPrecision: boolean | undefined;
    readonly calcCompleted: boolean | undefined;
    readonly calcOnSave: boolean | undefined;
    readonly concurrentCalc: boolean | undefined;
    readonly concurrentManualCount: number | undefined;
    readonly forceFullCalc: boolean | undefined;
}

/** @public */
export interface UnknownExtension {
    readonly type: 'unknown';
    readonly uri: string | undefined;
    readonly node: XmlNode;
}

/** @public */
export interface WorkbookPart extends XmlPartModel {
    readonly fileVersion: FileVersion | undefined;
    readonly workbookPr: WorkbookPr | undefined;
    readonly workbookProtection: WorkbookProtection | undefined;
    readonly bookViews: readonly WorkbookView[];
    /** 忠实保留 `<sheets>` 中声明的全部 `<sheet>`（含 chartsheet / dialogsheet）。 */
    readonly sheets: readonly WorkbookSheetRef[];
    readonly externalReferences: readonly ExternalReferenceRef[];
    readonly definedNames: readonly DefinedName[];
    readonly calcPr: CalcPr | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export type PhoneticType =
    | 'halfwidthKatakana'
    | 'fullwidthKatakana'
    | 'Hiragana'
    | 'noConversion';

/** @public */
export type PhoneticAlignment = 'noControl' | 'left' | 'center' | 'distributed';

/** @public */
export interface RichTextRun {
    readonly rPr: RunPr | undefined;
    readonly t: string;
}

/** @public */
export interface PhoneticRun {
    readonly sb: number;
    readonly eb: number;
    readonly t: string;
}

/** @public */
export interface PhoneticPr {
    readonly fontId: number;
    readonly type: PhoneticType | undefined;
    readonly alignment: PhoneticAlignment | undefined;
}

/** @public */
export interface RichText {
    readonly t: string | undefined;
    readonly r: readonly RichTextRun[];
    readonly rPh: readonly PhoneticRun[];
    readonly phoneticPr: PhoneticPr | undefined;
}

/** @public */
export function richTextToPlainText(rt: RichText): string;

/** @public */
export interface SharedStringsPart extends XmlPartModel {
    readonly count: number | undefined;
    readonly uniqueCount: number | undefined;
    readonly si: readonly RichText[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export type SheetDimension = CellRange;

/** @public */
export type MergeCell = CellRange;

/** @public */
export interface SheetFormatPr {
    readonly baseColWidth: number | undefined;
    readonly defaultColWidth: number | undefined;
    readonly defaultRowHeight: number;
    readonly customHeight: boolean | undefined;
    readonly zeroHeight: boolean | undefined;
    readonly outlineLevelRow: number | undefined;
    readonly outlineLevelCol: number | undefined;
    readonly thickTop: boolean | undefined;
    readonly thickBottom: boolean | undefined;
}

/** @public */
export interface Col {
    readonly min: number;
    readonly max: number;
    readonly width: number | undefined;
    readonly style: number | undefined;
    readonly hidden: boolean | undefined;
    readonly bestFit: boolean | undefined;
    readonly customWidth: boolean | undefined;
    readonly outlineLevel: number | undefined;
    readonly collapsed: boolean | undefined;
    readonly phonetic: boolean | undefined;
}

/** @public */
export type CellType = 'b' | 'd' | 'e' | 'inlineStr' | 'n' | 's' | 'str';

/** @public */
export type FormulaType = 'normal' | 'shared' | 'array' | 'dataTable';

/** @public */
export interface CellFormula {
    readonly t: FormulaType | undefined;
    readonly ref: string | undefined;
    readonly si: number | undefined;
    readonly aca: boolean | undefined;
    readonly ca: boolean | undefined;
    readonly dt2D: boolean | undefined;
    readonly dtr: boolean | undefined;
    readonly del1: boolean | undefined;
    readonly del2: boolean | undefined;
    readonly r1: string | undefined;
    readonly r2: string | undefined;
    readonly text: string | undefined;
}

/** @public */
export interface Cell {
    readonly ref: string;
    readonly row: number;
    readonly col: number;
    readonly t: CellType | undefined;
    readonly s: number | undefined;
    readonly cm: number | undefined;
    readonly vm: number | undefined;
    readonly ph: boolean | undefined;
    /** 原始 `<v>` 文本；省略 `<v>` 时为 `undefined`，自闭合 `<v/>` 或空 `<v></v>` 为 `''`。 */
    readonly v: string | undefined;
    /** `<is>` 富文本提取并解码后的文本；省略 `<is>` 时为 `undefined`。 */
    readonly is: RichText | undefined;
    readonly f: CellFormula | undefined;
}

/** @public */
export interface Row {
    readonly row: number;
    readonly spans: string | undefined;
    readonly s: number | undefined;
    readonly customFormat: boolean | undefined;
    readonly ht: number | undefined;
    readonly customHeight: boolean | undefined;
    readonly hidden: boolean | undefined;
    readonly outlineLevel: number | undefined;
    readonly collapsed: boolean | undefined;
    readonly thickTop: boolean | undefined;
    readonly thickBot: boolean | undefined;
    readonly ph: boolean | undefined;
    readonly cells: ReadonlyMap<number, Cell>;
}

/** @public */
export interface OutlinePr {
    readonly applyStyles: boolean | undefined;
    readonly summaryBelow: boolean | undefined;
    readonly summaryRight: boolean | undefined;
    readonly showOutlineSymbols: boolean | undefined;
}

/** @public */
export interface PageSetUpPr {
    readonly autoPageBreaks: boolean | undefined;
    readonly fitToPage: boolean | undefined;
}

/** @public */
export interface SheetPr {
    readonly syncHorizontal: boolean | undefined;
    readonly syncVertical: boolean | undefined;
    readonly syncRef: string | undefined;
    readonly transitionEvaluation: boolean | undefined;
    readonly transitionEntry: boolean | undefined;
    readonly published: boolean | undefined;
    readonly codeName: string | undefined;
    readonly filterMode: boolean | undefined;
    readonly enableFormatConditionsCalculation: boolean | undefined;
    readonly tabColor: StyleColor | undefined;
    readonly outlinePr: OutlinePr | undefined;
    readonly pageSetUpPr: PageSetUpPr | undefined;
}

/** @public */
export type SheetViewType = 'normal' | 'pageBreakPreview' | 'pageLayout';

/** @public */
export type PanePosition = 'bottomRight' | 'topRight' | 'bottomLeft' | 'topLeft';

/** @public */
export type PaneState = 'split' | 'frozen' | 'frozenSplit';

/** @public */
export interface Pane {
    readonly xSplit: number | undefined;
    readonly ySplit: number | undefined;
    readonly topLeftCell: string | undefined;
    readonly activePane: PanePosition | undefined;
    readonly state: PaneState | undefined;
}

/** @public */
export interface Selection {
    readonly pane: PanePosition | undefined;
    readonly activeCell: string | undefined;
    readonly activeCellId: number | undefined;
    readonly sqref: string | undefined;
}

/** @public */
export interface SheetView {
    readonly workbookViewId: number;
    readonly windowProtection: boolean | undefined;
    readonly showFormulas: boolean | undefined;
    readonly showGridLines: boolean | undefined;
    readonly showRowColHeaders: boolean | undefined;
    readonly showZeros: boolean | undefined;
    readonly rightToLeft: boolean | undefined;
    readonly tabSelected: boolean | undefined;
    readonly showRuler: boolean | undefined;
    readonly showOutlineSymbols: boolean | undefined;
    readonly defaultGridColor: boolean | undefined;
    readonly showWhiteSpace: boolean | undefined;
    readonly view: SheetViewType | undefined;
    readonly topLeftCell: string | undefined;
    readonly colorId: number | undefined;
    readonly zoomScale: number | undefined;
    readonly zoomScaleNormal: number | undefined;
    readonly zoomScaleSheetLayoutView: number | undefined;
    readonly zoomScalePageLayoutView: number | undefined;
    readonly pane: Pane | undefined;
    readonly selections: readonly Selection[];
}

/** @public */
export type PageOrder = 'downThenOver' | 'overThenDown';

/** @public */
export type PageOrientation = 'default' | 'portrait' | 'landscape';

/** @public */
export type CellCommentsPrint = 'none' | 'asDisplayed' | 'atEnd';

/** @public */
export type PrintError = 'displayed' | 'blank' | 'dash' | 'NA';

/** @public */
export interface PageMargins {
    readonly left: number;
    readonly right: number;
    readonly top: number;
    readonly bottom: number;
    readonly header: number;
    readonly footer: number;
}

/** @public */
export interface PageSetup {
    readonly paperSize: number | undefined;
    readonly paperHeight: string | undefined;
    readonly paperWidth: string | undefined;
    readonly scale: number | undefined;
    readonly firstPageNumber: number | undefined;
    readonly fitToWidth: number | undefined;
    readonly fitToHeight: number | undefined;
    readonly pageOrder: PageOrder | undefined;
    readonly orientation: PageOrientation | undefined;
    readonly usePrinterDefaults: boolean | undefined;
    readonly blackAndWhite: boolean | undefined;
    readonly draft: boolean | undefined;
    readonly cellComments: CellCommentsPrint | undefined;
    readonly useFirstPageNumber: boolean | undefined;
    readonly errors: PrintError | undefined;
    readonly horizontalDpi: number | undefined;
    readonly verticalDpi: number | undefined;
    readonly copies: number | undefined;
    readonly rId: string | undefined;
}

/** @public */
export type DataValidationType =
    | 'none'
    | 'whole'
    | 'decimal'
    | 'list'
    | 'date'
    | 'time'
    | 'textLength'
    | 'custom';

/** @public */
export type DataValidationOperator =
    | 'between'
    | 'notBetween'
    | 'equal'
    | 'notEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'greaterThan'
    | 'greaterThanOrEqual';

/** @public */
export type DataValidationErrorStyle = 'stop' | 'warning' | 'information';

/** @public */
export type DataValidationImeMode =
    | 'noControl'
    | 'off'
    | 'on'
    | 'disabled'
    | 'hiragana'
    | 'fullKatakana'
    | 'halfKatakana'
    | 'fullAlpha'
    | 'halfAlpha'
    | 'fullHangul'
    | 'halfHangul';

/** @public */
export interface DataValidation {
    readonly sqref: string;
    readonly type: DataValidationType | undefined;
    readonly errorStyle: DataValidationErrorStyle | undefined;
    readonly imeMode: DataValidationImeMode | undefined;
    readonly operator: DataValidationOperator | undefined;
    readonly allowBlank: boolean | undefined;
    readonly showDropDown: boolean | undefined;
    readonly showInputMessage: boolean | undefined;
    readonly showErrorMessage: boolean | undefined;
    readonly errorTitle: string | undefined;
    readonly error: string | undefined;
    readonly promptTitle: string | undefined;
    readonly prompt: string | undefined;
    readonly formula1: string | undefined;
    readonly formula2: string | undefined;
}

/** @public */
export interface DataValidations {
    readonly disablePrompts: boolean | undefined;
    readonly xWindow: number | undefined;
    readonly yWindow: number | undefined;
    readonly dataValidations: readonly DataValidation[];
}

/** @public */
export interface Hyperlink {
    readonly ref: string;
    readonly rId: string | undefined;
    readonly location: string | undefined;
    readonly tooltip: string | undefined;
    readonly display: string | undefined;
}

/** @public */
export interface TablePartRef {
    readonly rId: string;
}

/** @public */
export type IconSetType =
    | '3Arrows'
    | '3ArrowsGray'
    | '3Flags'
    | '3TrafficLights1'
    | '3TrafficLights2'
    | '3Signs'
    | '3Symbols'
    | '3Symbols2'
    | '4Arrows'
    | '4ArrowsGray'
    | '4RedToBlack'
    | '4Rating'
    | '4TrafficLights'
    | '5Arrows'
    | '5ArrowsGray'
    | '5Rating'
    | '5Quarters';

/** @public */
export type CalendarType =
    | 'gregorian'
    | 'gregorianUs'
    | 'gregorianMeFrench'
    | 'gregorianArabic'
    | 'hijri'
    | 'hebrew'
    | 'taiwan'
    | 'japan'
    | 'thai'
    | 'korea'
    | 'saka'
    | 'gregorianXlitEnglish'
    | 'gregorianXlitFrench'
    | 'none';

/** @public */
export type DateTimeGrouping = 'year' | 'month' | 'day' | 'hour' | 'minute' | 'second';

/** @public */
export type FilterOperator =
    | 'equal'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'notEqual'
    | 'greaterThanOrEqual'
    | 'greaterThan';

/** @public */
export type DynamicFilterType =
    | 'null'
    | 'aboveAverage'
    | 'belowAverage'
    | 'tomorrow'
    | 'today'
    | 'yesterday'
    | 'nextWeek'
    | 'thisWeek'
    | 'lastWeek'
    | 'nextMonth'
    | 'thisMonth'
    | 'lastMonth'
    | 'nextQuarter'
    | 'thisQuarter'
    | 'lastQuarter'
    | 'nextYear'
    | 'thisYear'
    | 'lastYear'
    | 'yearToDate'
    | 'Q1'
    | 'Q2'
    | 'Q3'
    | 'Q4'
    | 'M1'
    | 'M2'
    | 'M3'
    | 'M4'
    | 'M5'
    | 'M6'
    | 'M7'
    | 'M8'
    | 'M9'
    | 'M10'
    | 'M11'
    | 'M12';

/** @public */
export type SortMethod = 'stroke' | 'pinYin' | 'none';

/** @public */
export type SortBy = 'value' | 'cellColor' | 'fontColor' | 'icon';

/** @public */
export interface Filter {
    readonly val: string | undefined;
}

/** @public */
export interface DateGroupItem {
    readonly year: number;
    readonly month: number | undefined;
    readonly day: number | undefined;
    readonly hour: number | undefined;
    readonly minute: number | undefined;
    readonly second: number | undefined;
    readonly dateTimeGrouping: DateTimeGrouping;
}

/** @public */
export interface Filters {
    readonly blank: boolean | undefined;
    readonly calendarType: CalendarType | undefined;
    readonly filters: readonly Filter[];
    readonly dateGroupItems: readonly DateGroupItem[];
}

/** @public */
export interface CustomFilter {
    readonly operator: FilterOperator | undefined;
    readonly val: string | undefined;
}

/** @public */
export interface CustomFilters {
    readonly and: boolean | undefined;
    readonly customFilters: readonly CustomFilter[];
}

/** @public */
export interface Top10Filter {
    readonly top: boolean | undefined;
    readonly percent: boolean | undefined;
    readonly val: number;
    readonly filterVal: number | undefined;
}

/** @public */
export interface DynamicFilter {
    readonly type: DynamicFilterType;
    readonly val: number | undefined;
    readonly valIso: string | undefined;
    readonly maxVal: number | undefined;
    readonly maxValIso: string | undefined;
}

/** @public */
export interface ColorFilter {
    readonly dxfId: number | undefined;
    readonly cellColor: boolean | undefined;
}

/** @public */
export interface IconFilter {
    readonly iconSet: IconSetType;
    readonly iconId: number | undefined;
}

/** @public */
export interface FilterColumn {
    readonly colId: number;
    readonly hiddenButton: boolean | undefined;
    readonly showButton: boolean | undefined;
    readonly filters: Filters | undefined;
    readonly top10: Top10Filter | undefined;
    readonly customFilters: CustomFilters | undefined;
    readonly dynamicFilter: DynamicFilter | undefined;
    readonly colorFilter: ColorFilter | undefined;
    readonly iconFilter: IconFilter | undefined;
}

/** @public */
export interface SortCondition {
    readonly ref: string;
    readonly descending: boolean | undefined;
    readonly sortBy: SortBy | undefined;
    readonly customList: string | undefined;
    readonly dxfId: number | undefined;
    readonly iconSet: IconSetType | undefined;
    readonly iconId: number | undefined;
}

/** @public */
export interface SortState {
    readonly ref: string;
    readonly columnSort: boolean | undefined;
    readonly caseSensitive: boolean | undefined;
    readonly sortMethod: SortMethod | undefined;
    readonly sortConditions: readonly SortCondition[];
}

/** @public */
export interface AutoFilter {
    readonly ref: string | undefined;
    readonly filterColumns: readonly FilterColumn[];
    readonly sortState: SortState | undefined;
}

/** @public */
export type CfType =
    | 'expression'
    | 'cellIs'
    | 'colorScale'
    | 'dataBar'
    | 'iconSet'
    | 'top10'
    | 'uniqueValues'
    | 'duplicateValues'
    | 'containsText'
    | 'notContainsText'
    | 'beginsWith'
    | 'endsWith'
    | 'containsBlanks'
    | 'notContainsBlanks'
    | 'containsErrors'
    | 'notContainsErrors'
    | 'timePeriod'
    | 'aboveAverage';

/** @public */
export type ConditionalFormattingOperator =
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'equal'
    | 'notEqual'
    | 'greaterThanOrEqual'
    | 'greaterThan'
    | 'between'
    | 'notBetween'
    | 'containsText'
    | 'notContains'
    | 'beginsWith'
    | 'endsWith';

/** @public */
export type TimePeriod =
    | 'today'
    | 'yesterday'
    | 'tomorrow'
    | 'last7Days'
    | 'thisMonth'
    | 'lastMonth'
    | 'nextMonth'
    | 'thisWeek'
    | 'lastWeek'
    | 'nextWeek';

/** @public */
export type CfvoType = 'num' | 'percent' | 'max' | 'min' | 'formula' | 'percentile';

/** @public */
export interface Cfvo {
    readonly type: CfvoType;
    readonly val: string | undefined;
    readonly gte: boolean | undefined;
}

/** @public */
export interface ColorScale {
    readonly cfvos: readonly Cfvo[];
    readonly colors: readonly StyleColor[];
}

/** @public */
export interface DataBar {
    readonly minLength: number | undefined;
    readonly maxLength: number | undefined;
    readonly showValue: boolean | undefined;
    readonly cfvos: readonly Cfvo[];
    readonly color: StyleColor;
}

/** @public */
export interface IconSet {
    readonly iconSet: IconSetType | undefined;
    readonly showValue: boolean | undefined;
    readonly percent: boolean | undefined;
    readonly reverse: boolean | undefined;
    readonly cfvos: readonly Cfvo[];
}

/** @public */
export interface CfRule {
    readonly priority: number;
    readonly type: CfType | undefined;
    readonly dxfId: number | undefined;
    readonly stopIfTrue: boolean | undefined;
    readonly aboveAverage: boolean | undefined;
    readonly percent: boolean | undefined;
    readonly bottom: boolean | undefined;
    readonly operator: ConditionalFormattingOperator | undefined;
    readonly text: string | undefined;
    readonly timePeriod: TimePeriod | undefined;
    readonly rank: number | undefined;
    readonly stdDev: number | undefined;
    readonly equalAverage: boolean | undefined;
    readonly formulas: readonly string[];
    readonly colorScale: ColorScale | undefined;
    readonly dataBar: DataBar | undefined;
    readonly iconSet: IconSet | undefined;
}

/** @public */
export interface ConditionalFormatting {
    readonly pivot: boolean | undefined;
    readonly sqref: string | undefined;
    readonly cfRules: readonly CfRule[];
}

/** @public */
export interface SheetProtection {
    readonly password: string | undefined;
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinCount: number | undefined;
    readonly sheet: boolean | undefined;
    readonly objects: boolean | undefined;
    readonly scenarios: boolean | undefined;
    readonly formatCells: boolean | undefined;
    readonly formatColumns: boolean | undefined;
    readonly formatRows: boolean | undefined;
    readonly insertColumns: boolean | undefined;
    readonly insertRows: boolean | undefined;
    readonly insertHyperlinks: boolean | undefined;
    readonly deleteColumns: boolean | undefined;
    readonly deleteRows: boolean | undefined;
    readonly selectLockedCells: boolean | undefined;
    readonly sort: boolean | undefined;
    readonly autoFilter: boolean | undefined;
    readonly pivotTables: boolean | undefined;
    readonly selectUnlockedCells: boolean | undefined;
}

/** @public */
export interface HeaderFooter {
    readonly differentOddEven: boolean | undefined;
    readonly differentFirst: boolean | undefined;
    readonly scaleWithDoc: boolean | undefined;
    readonly alignWithMargins: boolean | undefined;
    readonly oddHeader: string | undefined;
    readonly oddFooter: string | undefined;
    readonly evenHeader: string | undefined;
    readonly evenFooter: string | undefined;
    readonly firstHeader: string | undefined;
    readonly firstFooter: string | undefined;
}

/** @public */
export interface WorksheetRelRef {
    readonly rId: string;
}

/** @public */
export interface WorksheetPart extends XmlPartModel {
    readonly sheetPr: SheetPr | undefined;
    readonly dimension: SheetDimension | undefined;
    readonly sheetViews: readonly SheetView[];
    readonly sheetFormatPr: SheetFormatPr | undefined;
    readonly cols: readonly Col[];
    readonly rows: ReadonlyMap<number, Row>;
    readonly sheetProtection: SheetProtection | undefined;
    readonly protectedRanges: readonly ProtectedRange[];
    readonly autoFilter: AutoFilter | undefined;
    readonly sortState: SortState | undefined;
    readonly mergeCells: readonly MergeCell[];
    readonly phoneticPr: PhoneticPr | undefined;
    readonly conditionalFormattings: readonly ConditionalFormatting[];
    readonly dataValidations: DataValidations | undefined;
    readonly hyperlinks: readonly Hyperlink[];
    readonly printOptions: PrintOptions | undefined;
    readonly pageMargins: PageMargins | undefined;
    readonly pageSetup: PageSetup | undefined;
    readonly headerFooter: HeaderFooter | undefined;
    readonly rowBreaks: PageBreaks | undefined;
    readonly colBreaks: PageBreaks | undefined;
    readonly ignoredErrors: readonly IgnoredError[];
    readonly drawing: WorksheetRelRef | undefined;
    readonly legacyDrawing: WorksheetRelRef | undefined;
    readonly legacyDrawingHF: WorksheetRelRef | undefined;
    readonly picture: WorksheetRelRef | undefined;
    readonly tableParts: readonly TablePartRef[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export type TableType = 'worksheet' | 'xml' | 'queryTable';

/** @public */
export type TotalsRowFunction =
    | 'none'
    | 'sum'
    | 'min'
    | 'max'
    | 'average'
    | 'count'
    | 'countNums'
    | 'stdDev'
    | 'var'
    | 'custom';

/** @public */
export interface TableFormula {
    readonly array: boolean | undefined;
    readonly text: string;
}

/** @public */
export interface XmlColumnPr {
    readonly mapId: number;
    readonly xpath: string;
    readonly denormalized: boolean | undefined;
    readonly xmlDataType: string;
}

/** @public */
export interface TableColumn {
    readonly id: number;
    readonly uniqueName: string | undefined;
    readonly name: string;
    readonly totalsRowFunction: TotalsRowFunction | undefined;
    readonly totalsRowLabel: string | undefined;
    readonly queryTableFieldId: number | undefined;
    readonly headerRowDxfId: number | undefined;
    readonly dataDxfId: number | undefined;
    readonly totalsRowDxfId: number | undefined;
    readonly headerRowCellStyle: string | undefined;
    readonly dataCellStyle: string | undefined;
    readonly totalsRowCellStyle: string | undefined;
    readonly calculatedColumnFormula: TableFormula | undefined;
    readonly totalsRowFormula: TableFormula | undefined;
    readonly xmlColumnPr: XmlColumnPr | undefined;
}

/** @public */
export interface TableStyleInfo {
    readonly name: string | undefined;
    readonly showFirstColumn: boolean | undefined;
    readonly showLastColumn: boolean | undefined;
    readonly showRowStripes: boolean | undefined;
    readonly showColumnStripes: boolean | undefined;
}

/** @public */
export interface TablePart extends XmlPartModel {
    readonly id: number;
    readonly name: string | undefined;
    readonly displayName: string;
    readonly comment: string | undefined;
    readonly ref: string;
    readonly tableType: TableType | undefined;
    readonly headerRowCount: number | undefined;
    readonly insertRow: boolean | undefined;
    readonly insertRowShift: boolean | undefined;
    readonly totalsRowCount: number | undefined;
    readonly totalsRowShown: boolean | undefined;
    readonly published: boolean | undefined;
    readonly headerRowDxfId: number | undefined;
    readonly dataDxfId: number | undefined;
    readonly totalsRowDxfId: number | undefined;
    readonly headerRowBorderDxfId: number | undefined;
    readonly tableBorderDxfId: number | undefined;
    readonly totalsRowBorderDxfId: number | undefined;
    readonly headerRowCellStyle: string | undefined;
    readonly dataCellStyle: string | undefined;
    readonly totalsRowCellStyle: string | undefined;
    readonly connectionId: number | undefined;
    readonly autoFilter: AutoFilter | undefined;
    readonly sortState: SortState | undefined;
    readonly tableColumns: readonly TableColumn[];
    readonly tableStyleInfo: TableStyleInfo | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface SheetComment {
    readonly ref: string;
    readonly authorId: number;
    readonly guid: string | undefined;
    readonly shapeId: number | undefined;
    readonly text: RichText;
}

/** @public */
export interface CommentsPart extends XmlPartModel {
    readonly authors: readonly string[];
    readonly commentList: readonly SheetComment[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface MetadataType {
    readonly name: string;
    readonly minSupportedVersion: number;
    readonly ghostRow: boolean | undefined;
    readonly ghostCol: boolean | undefined;
    readonly edit: boolean | undefined;
    readonly delete: boolean | undefined;
    readonly copy: boolean | undefined;
    readonly pasteAll: boolean | undefined;
    readonly pasteFormulas: boolean | undefined;
    readonly pasteValues: boolean | undefined;
    readonly pasteFormats: boolean | undefined;
    readonly pasteComments: boolean | undefined;
    readonly pasteDataValidation: boolean | undefined;
    readonly pasteBorders: boolean | undefined;
    readonly pasteColWidths: boolean | undefined;
    readonly pasteNumberFormats: boolean | undefined;
    readonly merge: boolean | undefined;
    readonly splitFirst: boolean | undefined;
    readonly splitAll: boolean | undefined;
    readonly rowColShift: boolean | undefined;
    readonly clearAll: boolean | undefined;
    readonly clearFormats: boolean | undefined;
    readonly clearContents: boolean | undefined;
    readonly clearComments: boolean | undefined;
    readonly assign: boolean | undefined;
    readonly coerce: boolean | undefined;
    readonly adjust: boolean | undefined;
    readonly cellMeta: boolean | undefined;
}

/** @public */
export interface MetadataRecord {
    readonly t: number;
    readonly v: number;
}

/** @public */
export interface MetadataBlock {
    readonly rc: readonly MetadataRecord[];
}

/** @public */
export interface DynamicArrayPropertiesExtension {
    readonly type: 'dynamicArrayProperties';
    readonly uri: string;
    readonly fDynamic: boolean | undefined;
    readonly fCollapsed: boolean | undefined;
}

/** @public */
export type FutureMetadataExtension = DynamicArrayPropertiesExtension | UnknownExtension;

/** @public */
export interface FutureMetadataBlock {
    readonly extLst: readonly FutureMetadataExtension[];
}

/** @public */
export interface FutureMetadata {
    readonly name: string;
    readonly count: number | undefined;
    readonly bk: readonly FutureMetadataBlock[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface MetadataPart extends XmlPartModel {
    readonly metadataTypes: readonly MetadataType[];
    readonly metadataStrings: readonly string[];
    readonly futureMetadata: readonly FutureMetadata[];
    readonly cellMetadata: readonly MetadataBlock[];
    readonly valueMetadata: readonly MetadataBlock[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface CalcCell {
    readonly r: string | undefined;
    readonly ref: string | undefined;
    readonly i: number | undefined;
    readonly s: boolean | undefined;
    readonly l: boolean | undefined;
    readonly t: boolean | undefined;
    readonly a: boolean | undefined;
}

/** @public */
export interface CalcChainPart extends XmlPartModel {
    readonly c: readonly CalcCell[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export type DocPropVectorBaseType =
    | 'variant'
    | 'i1'
    | 'i2'
    | 'i4'
    | 'i8'
    | 'ui1'
    | 'ui2'
    | 'ui4'
    | 'ui8'
    | 'r4'
    | 'r8'
    | 'lpstr'
    | 'lpwstr'
    | 'bstr'
    | 'date'
    | 'filetime'
    | 'bool'
    | 'cy'
    | 'error'
    | 'clsid';

/** @public */
export type DocPropArrayBaseType =
    | 'variant'
    | 'i1'
    | 'i2'
    | 'i4'
    | 'int'
    | 'ui1'
    | 'ui2'
    | 'ui4'
    | 'uint'
    | 'r4'
    | 'r8'
    | 'decimal'
    | 'bstr'
    | 'date'
    | 'bool'
    | 'cy'
    | 'error';

/** @public */
export interface DocPropVector {
    readonly type: 'vector';
    readonly baseType: DocPropVectorBaseType;
    readonly size: number;
    readonly items: readonly DocPropVariant[];
}

/** @public */
export interface DocPropArray {
    readonly type: 'array';
    readonly baseType: DocPropArrayBaseType;
    readonly lBounds: number;
    readonly uBounds: number;
    readonly items: readonly DocPropVariant[];
}

/** @public */
export interface DocPropVstream {
    readonly type: 'vstream';
    readonly version: string | undefined;
    readonly value: string;
}

/** @public */
export type DocPropVariant =
    | { readonly type: 'empty' }
    | { readonly type: 'null' }
    | { readonly type: 'i1' | 'i2' | 'i4' | 'int' | 'ui1' | 'ui2' | 'ui4' | 'uint'; readonly value: number }
    | { readonly type: 'i8' | 'ui8'; readonly value: string }
    | { readonly type: 'r4' | 'r8'; readonly value: number }
    | { readonly type: 'decimal'; readonly value: string }
    | { readonly type: 'lpstr' | 'lpwstr' | 'bstr'; readonly value: string }
    | { readonly type: 'date' | 'filetime'; readonly value: string }
    | { readonly type: 'bool'; readonly value: boolean }
    | { readonly type: 'cy' | 'error' | 'clsid'; readonly value: string }
    | { readonly type: 'blob' | 'oblob' | 'stream' | 'ostream' | 'storage' | 'ostorage'; readonly value: string }
    | DocPropVstream
    | { readonly type: 'variant'; readonly value: DocPropVariant }
    | DocPropVector
    | DocPropArray;

/** @public */
export interface ExtendedPropertiesPart extends XmlPartModel {
    readonly Template: string | undefined;
    readonly Manager: string | undefined;
    readonly Company: string | undefined;
    readonly Pages: number | undefined;
    readonly Words: number | undefined;
    readonly Characters: number | undefined;
    readonly PresentationFormat: string | undefined;
    readonly Lines: number | undefined;
    readonly Paragraphs: number | undefined;
    readonly Slides: number | undefined;
    readonly Notes: number | undefined;
    readonly TotalTime: number | undefined;
    readonly HiddenSlides: number | undefined;
    readonly MMClips: number | undefined;
    readonly ScaleCrop: boolean | undefined;
    readonly HeadingPairs: DocPropVector | undefined;
    readonly TitlesOfParts: DocPropVector | undefined;
    readonly LinksUpToDate: boolean | undefined;
    readonly CharactersWithSpaces: number | undefined;
    readonly SharedDoc: boolean | undefined;
    readonly HyperlinkBase: string | undefined;
    readonly HLinks: DocPropVector | undefined;
    readonly HyperlinksChanged: boolean | undefined;
    readonly DigSig: string | undefined;
    readonly Application: string | undefined;
    readonly AppVersion: string | undefined;
    readonly DocSecurity: number | undefined;
}

/** @public */
export interface CustomProperty {
    readonly fmtid: string;
    readonly pid: number;
    readonly name: string | undefined;
    readonly linkTarget: string | undefined;
    readonly value: DocPropVariant;
}

/** @public */
export interface CustomPropertiesPart extends XmlPartModel {
    readonly properties: readonly CustomProperty[];
}

/** @public */
export interface ExternalSheetName {
    readonly val: string | undefined;
}

/** @public */
export interface ExternalDefinedName {
    readonly name: string;
    readonly refersTo: string | undefined;
    readonly sheetId: number | undefined;
}

/** @public */
export interface ExternalCell {
    readonly r: string | undefined;
    readonly t: CellType | undefined;
    readonly vm: number | undefined;
    readonly v: string | undefined;
}

/** @public */
export interface ExternalRow {
    readonly r: number;
    readonly cells: readonly ExternalCell[];
}

/** @public */
export interface ExternalSheetData {
    readonly sheetId: number;
    readonly refreshError: boolean | undefined;
    readonly rows: readonly ExternalRow[];
}

/** @public */
export interface ExternalBook {
    readonly rId: string;
    readonly sheetNames: readonly ExternalSheetName[];
    readonly definedNames: readonly ExternalDefinedName[];
    readonly sheetDataSet: readonly ExternalSheetData[];
}

/** @public */
export type DdeValueType = 'nil' | 'b' | 'n' | 'e' | 'str';

/** @public */
export interface DdeValue {
    readonly t: DdeValueType | undefined;
    readonly val: string;
}

/** @public */
export interface DdeValues {
    readonly rows: number | undefined;
    readonly cols: number | undefined;
    readonly values: readonly DdeValue[];
}

/** @public */
export interface DdeItem {
    readonly name: string | undefined;
    readonly ole: boolean | undefined;
    readonly advise: boolean | undefined;
    readonly preferPic: boolean | undefined;
    readonly values: DdeValues | undefined;
}

/** @public */
export interface DdeLink {
    readonly ddeService: string;
    readonly ddeTopic: string;
    readonly ddeItems: readonly DdeItem[];
}

/** @public */
export interface OleItem {
    readonly name: string;
    readonly icon: boolean | undefined;
    readonly advise: boolean | undefined;
    readonly preferPic: boolean | undefined;
}

/** @public */
export interface OleLink {
    readonly rId: string;
    readonly progId: string;
    readonly oleItems: readonly OleItem[];
}

/** @public */
export interface ExternalLinkPart extends XmlPartModel {
    readonly externalBook: ExternalBook | undefined;
    readonly ddeLink: DdeLink | undefined;
    readonly oleLink: OleLink | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface ChartsheetPr {
    readonly published: boolean | undefined;
    readonly codeName: string | undefined;
    readonly tabColor: StyleColor | undefined;
}

/** @public */
export interface ChartsheetView {
    readonly tabSelected: boolean | undefined;
    readonly zoomScale: number | undefined;
    readonly workbookViewId: number;
    readonly zoomToFit: boolean | undefined;
}

/** @public */
export interface ChartsheetProtection {
    readonly password: string | undefined;
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinCount: number | undefined;
    readonly content: boolean | undefined;
    readonly objects: boolean | undefined;
}

/** @public */
export interface ChartsheetPageSetup {
    readonly paperSize: number | undefined;
    readonly paperHeight: string | undefined;
    readonly paperWidth: string | undefined;
    readonly firstPageNumber: number | undefined;
    readonly orientation: PageOrientation | undefined;
    readonly usePrinterDefaults: boolean | undefined;
    readonly blackAndWhite: boolean | undefined;
    readonly draft: boolean | undefined;
    readonly useFirstPageNumber: boolean | undefined;
    readonly horizontalDpi: number | undefined;
    readonly verticalDpi: number | undefined;
    readonly copies: number | undefined;
    readonly rId: string | undefined;
}

/** @public */
export interface ChartsheetPart extends XmlPartModel {
    readonly sheetPr: ChartsheetPr | undefined;
    readonly sheetViews: readonly ChartsheetView[];
    readonly sheetProtection: ChartsheetProtection | undefined;
    readonly pageMargins: PageMargins | undefined;
    readonly pageSetup: ChartsheetPageSetup | undefined;
    readonly headerFooter: HeaderFooter | undefined;
    readonly drawing: WorksheetRelRef;
    readonly legacyDrawing: WorksheetRelRef | undefined;
    readonly legacyDrawingHF: WorksheetRelRef | undefined;
    readonly picture: WorksheetRelRef | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface Person {
    readonly displayName: string;
    readonly id: string;
    readonly userId: string | undefined;
    readonly providerId: string | undefined;
}

/** @public */
export interface PersonsPart extends XmlPartModel {
    readonly persons: readonly Person[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface ThreadedCommentMention {
    readonly mentionpersonId: string;
    readonly mentionId: string;
    readonly startIndex: number;
    readonly length: number;
}

/** @public */
export interface ThreadedComment {
    readonly ref: string | undefined;
    readonly dT: string | undefined;
    readonly personId: string | undefined;
    readonly id: string | undefined;
    readonly parentId: string | undefined;
    readonly done: boolean | undefined;
    readonly text: string | undefined;
    readonly mentions: readonly ThreadedCommentMention[];
}

/** @public */
export interface ThreadedCommentsPart extends XmlPartModel {
    readonly threadedComments: readonly ThreadedComment[];
    readonly extLst: readonly UnknownExtension[];
}

/** @public */
export interface DrawingMarker {
    readonly col: number;
    readonly colOff: DrawingCoordinate;
    readonly row: number;
    readonly rowOff: DrawingCoordinate;
}

/** @public */
export type DrawingEditAs = 'twoCell' | 'oneCell' | 'absolute';

/** @public */
export interface DrawingClientData {
    readonly fLocksWithSheet: boolean | undefined;
    readonly fPrintsWithSheet: boolean | undefined;
}

/** @public */
export interface DrawingGraphic {
    readonly uri: string;
    readonly chartRId: string | undefined;
}

/** @public */
export interface DrawingShapeObject {
    readonly type: 'sp';
    readonly macro: string | undefined;
    readonly textlink: string | undefined;
    readonly fLocksText: boolean | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly spPr: DrawingShapeProperties;
    readonly txBody: DrawingTextBody | undefined;
}

/** @public */
export interface DrawingPictureObject {
    readonly type: 'pic';
    readonly macro: string | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly blipFill: DrawingBlipFill;
    readonly spPr: DrawingShapeProperties;
}

/** @public */
export interface DrawingConnectorObject {
    readonly type: 'cxnSp';
    readonly macro: string | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly spPr: DrawingShapeProperties;
}

/** @public */
export interface DrawingGraphicFrameObject {
    readonly type: 'graphicFrame';
    readonly macro: string | undefined;
    readonly fPublished: boolean | undefined;
    readonly cNvPr: DrawingNonVisualProps;
    readonly xfrm: DrawingTransform2D;
    readonly graphic: DrawingGraphic;
}

/** @public */
export interface DrawingGroupShapeObject {
    readonly type: 'grpSp';
    readonly cNvPr: DrawingNonVisualProps;
    readonly grpSpPr: DrawingGroupShapeProperties;
    readonly children: readonly DrawingObject[];
}

/** @public */
export interface DrawingContentPartObject {
    readonly type: 'contentPart';
    readonly rId: string;
}

/** @public */
export type DrawingObject =
    | DrawingShapeObject
    | DrawingPictureObject
    | DrawingConnectorObject
    | DrawingGraphicFrameObject
    | DrawingGroupShapeObject
    | DrawingContentPartObject;

/** @public */
export type DrawingAnchor =
    | {
          readonly type: 'twoCellAnchor';
          readonly editAs: DrawingEditAs | undefined;
          readonly from: DrawingMarker;
          readonly to: DrawingMarker;
          readonly object: DrawingObject;
          readonly clientData: DrawingClientData;
      }
    | {
          readonly type: 'oneCellAnchor';
          readonly from: DrawingMarker;
          readonly ext: DrawingSize2D;
          readonly object: DrawingObject;
          readonly clientData: DrawingClientData;
      }
    | {
          readonly type: 'absoluteAnchor';
          readonly pos: DrawingPoint2D;
          readonly ext: DrawingSize2D;
          readonly object: DrawingObject;
          readonly clientData: DrawingClientData;
      };

/** @public */
export interface DrawingPart extends XmlPartModel {
    readonly anchors: readonly DrawingAnchor[];
}
```

### 3.3 Facade：`facade/` 高层只读门面

```ts
/** @public */
export type OpenWorkbookOptions = OpenPackageOptions;

/** @public */
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook;

/** @public */
export type CellValueType = 'empty' | 'number' | 'string' | 'boolean' | 'error';

/** @public */
export type CellValue = number | string | boolean | null;

/** @public */
export interface ResolvedCellValue {
    readonly value: CellValue;
    readonly valueType: CellValueType;
}

/** @public */
export function resolveCellValue(
    cell: Cell,
    sharedStrings?: readonly string[],
    partPath?: string,
): ResolvedCellValue;

/** @public */
export type FSheet = FWorksheet | FChartsheet;

/** @public */
export type WorkbookTabKind = 'worksheet' | 'chartsheet' | 'other';

/** @public */
export interface WorkbookTab {
    /** 在 `workbook.xml` `<sheets>` 中的 0-based 原始位置（与 `activeTab`、`localSheetId` 同坐标系）。 */
    readonly tabIndex: number;
    readonly kind: WorkbookTabKind;
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
}

/** @public */
export interface WorkbookDefinedNameOptions {
    /** 目标工作表作用域（可传页签名或 `FSheet` 实例；大小写不敏感）。 */
    readonly sheet?: string | FSheet;
    /** 为 `true` 时仅匹配指定工作表的局部定义名称，不回退全局定义名称。 */
    readonly localOnly?: boolean;
}

/** @public */
export interface WorkbookTableMatch {
    readonly worksheet: FWorksheet;
    readonly table: TablePart;
}

/** @public */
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

/** @public */
export interface WorksheetParts {
    readonly worksheet: WorksheetPart;
    tables(): readonly TablePart[];
    comments(): CommentsPart | undefined;
    threadedComments(): ThreadedCommentsPart | undefined;
    drawing(): DrawingPart | undefined;
    charts(): readonly ChartPart[];
}

/** @public */
export interface ChartsheetParts {
    readonly chartsheet: ChartsheetPart;
    drawing(): DrawingPart;
    charts(): readonly ChartPart[];
}

/** @public */
export interface FHyperlink {
    readonly ref: string;
    readonly range: FRange;
    readonly target: string | undefined;
    readonly location: string | undefined;
    readonly tooltip: string | undefined;
    readonly display: string | undefined;
    readonly partModel: Hyperlink;
}

/** @public */
export interface FComment {
    readonly ref: string;
    readonly author: string;
    readonly text: string;
    readonly richText: RichText;
    readonly partModel: SheetComment;
}

/** @public */
export interface FThreadedCommentMention {
    readonly person: Person | undefined;
    readonly mentionId: string;
    readonly startIndex: number;
    readonly length: number;
    readonly partModel: ThreadedCommentMention;
}

/** @public */
export interface FThreadedComment {
    readonly id: string | undefined;
    readonly parentId: string | undefined;
    readonly ref: string | undefined;
    readonly createdAt: string | undefined;
    readonly done: boolean | undefined;
    readonly author: Person | undefined;
    readonly text: string | undefined;
    readonly mentions: readonly FThreadedCommentMention[];
    readonly partModel: ThreadedComment;
}

/** @public */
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

/** @public */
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

/** @public */
export class FWorksheet {
    readonly kind = 'worksheet' as const;
    /** 在 `workbook.xml` `<sheets>` 中的 0-based 原始位置（与 `activeTab`、`localSheetId` 同坐标系）。 */
    readonly tabIndex: number;
    readonly name: string;
    readonly sheetId: number;
    /** 规范默认可见状态（`<sheet state>` 省略时为 `'visible'`）。 */
    readonly state: SheetState;
    readonly path: string;
    readonly rawPart: Part;
    /** 工作表及关联子 Part 的 1:1 OOXML Part Model 统一按需入口。 */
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

/** @public */
export class FChartsheet {
    readonly kind = 'chartsheet' as const;
    /** 在 `workbook.xml` `<sheets>` 中的 0-based 原始位置（与 `activeTab`、`localSheetId` 同坐标系）。 */
    readonly tabIndex: number;
    readonly name: string;
    readonly sheetId: number;
    /** 规范默认可见状态（`<sheet state>` 省略时为 `'visible'`）。 */
    readonly state: SheetState;
    readonly path: string;
    readonly rawPart: Part;
    /** 图表工作表及关联子 Part 的 1:1 OOXML Part Model 统一按需入口。 */
    readonly parts: ChartsheetParts;

    xmlDocument(): XmlDocument;
}

/** @public */
export class FWorkbook {
    readonly date1904: boolean;
    /** 零解析的全页签元数据，按 `<sheets>` 原始顺序排列（`tabIndex` 与 `activeTab`、`localSheetId` 一致）。 */
    readonly tabs: readonly WorkbookTab[];
    /** 零解析的普通工作表名称列表（按 `<sheets>` 文档顺序）。 */
    readonly worksheetNames: readonly string[];
    /** 零解析的图表工作表名称列表（按 `<sheets>` 文档顺序）。 */
    readonly chartsheetNames: readonly string[];
    /** 工作簿及包级 1:1 OOXML Part Model 统一按需入口。 */
    readonly parts: WorkbookParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;

    static open(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook;

    xmlDocument(): XmlDocument;

    // 全页签视图（大小写不敏感按名查找；tabIndex 与 <sheets> 原始顺序一致）
    hasSheet(name: string): boolean;
    sheet(name: string): FSheet | undefined;
    sheetAt(tabIndex: number): FSheet | undefined;
    sheets(): readonly FSheet[];
    /** 按 `bookViews[0]?.activeTab ?? 0` 定位当前激活页签（可为 `FWorksheet` 或 `FChartsheet`）。 */
    activeSheet(): FSheet | undefined;

    // 过滤投影：普通工作表
    hasWorksheet(name: string): boolean;
    worksheet(name: string): FWorksheet | undefined;
    worksheetAt(index: number): FWorksheet | undefined;
    worksheets(): readonly FWorksheet[];

    // 过滤投影：图表工作表
    hasChartsheet(name: string): boolean;
    chartsheet(name: string): FChartsheet | undefined;
    chartsheetAt(index: number): FChartsheet | undefined;
    chartsheets(): readonly FChartsheet[];

    // 工作簿级跨表查找（名称/GUID 均大小写不敏感）与常用语义辅助
    definedName(name: string, options?: WorkbookDefinedNameOptions): DefinedName | undefined;
    definedNames(options?: WorkbookDefinedNameOptions): readonly DefinedName[];
    table(name: string): WorkbookTableMatch | undefined;
    tables(): readonly WorkbookTableMatch[];
    person(id: string): Person | undefined;
    sharedStrings(): readonly string[];
}
```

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
| `theme/theme*.xml` | 首次调用 `wb.parts.theme()` 时流式解析（由内部共享包 `@ooxml-inspector/drawingml` 提供） | `FWorkbook` 内缓存；无 `theme` 关系时返回 `undefined` |
| `drawings/drawing*.xml` | 首次调用 `ws.parts.drawing()` 或 `cs.parts.drawing()` 时流式解析 | `FWorksheet` / `FChartsheet` 与 `FWorkbook` 按路径缓存；`FWorksheet` 无 `<drawing>` 引用时返回 `undefined` |
| `charts/chart*.xml` | 首次调用 `ws.parts.charts()` 或 `cs.parts.charts()` 时流式解析（由内部共享包 `@ooxml-inspector/drawingml` 提供） | `FWorkbook` 按路径缓存、`FWorksheet` / `FChartsheet` 内缓存列表；无绘图或无图表时返回 `[]` |

## 4. 错误边界（`XlsxError` / `XlsxErrorCode` / `XlsxErrorOptions`）

底层 ZIP/OPC 错误（`OpcError`）与 XML 语法/UTF-8 错误（`XmlError`）原样透出；SpreadsheetML 领域结构错误抛出 `XlsxError`：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `INVALID_WORKBOOK` | `workbook.xml` 根节点、`<sheet>` 必填属性或枚举值不合法，或向 `definedName()`/`definedNames()` 传入不属于当前工作簿的 `FSheet` 实例 |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的 worksheet Part 不存在 |
| `INVALID_SHARED_STRINGS` | `sharedStrings` 关系存在但目标 Part 缺失，或根节点不是 `<sst>` |
| `INVALID_SHARED_STRING_INDEX` | Facade 解引用 `t="s"` 时索引非合法非负整数、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_WORKSHEET` | 工作表 XML 根节点不是 `<worksheet>`，或表级/行列/单元格标准属性缺失必填项或格式非法 |
| `INVALID_CELL_REF` | `<row r>`、`<c r>`、`<dimension ref>`、`<mergeCell ref>` 或 Facade 坐标/范围调用（`ws.cell()` / `ws.range()` / `ws.row()` / `ws.col()` / `range.contains()`）传入非法坐标或起止倒置范围 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、类型枚举或公式属性不合法 |
| `INVALID_STYLES` | `styles` 关系目标 Part 缺失、`styles.xml` 根节点不是 `<styleSheet>`，或样式记录节点缺失必填属性/单个必填子元素或格式非法 |
| `INVALID_TABLE` | `<tablePart r:id>` 关系/目标 Part 缺失、`table*.xml` 根节点不是 `<table>`，或表格定义缺失必填项、子元素乱序或属性非法 |
| `INVALID_COMMENTS` | `comments` 关系多于一个、目标 Part 缺失、`comments*.xml` 根节点不是 `<comments>`，或缺少 `<authors>`/`<commentList>`/`<text>` 或属性非法 |
| `INVALID_METADATA` | `sheetMetadata` 关系多于一个、目标 Part 缺失、`metadata.xml` 根节点不是 `<metadata>`，或子区块乱序、缺失必填项或属性非法 |
| `INVALID_CALC_CHAIN` | `calcChain` 关系多于一个、目标 Part 缺失、`calcChain.xml` 根节点不是 `<calcChain>`，或为空、子元素乱序或属性非法 |
| `INVALID_EXTENDED_PROPERTIES` | `extended-properties` 关系多于一个、目标 Part 缺失、`docProps/app.xml` 根节点不是 `<Properties>`，或重复/未知子元素、变体向量或标量值非法 |
| `INVALID_CUSTOM_PROPERTIES` | `custom-properties` 关系多于一个、目标 Part 缺失、`docProps/custom.xml` 根节点不是 `<Properties>`，或 `<property>` 缺失 `fmtid`/`pid`/子变体、`pid < 2`、重复 `(fmtid, pid)` 或变体值非法 |
| `INVALID_EXTERNAL_LINK` | `<externalReference r:id>` 关系/目标 Part 缺失或类型不是 `externalLink`、`externalLink*.xml` 根节点不是 `<externalLink>`，或子区块冲突/乱序、必填属性缺失或属性非法 |
| `INVALID_CHARTSHEET` | `<sheet r:id>` 对应的 `chartsheet` 目标 Part 缺失、`chartsheets/sheet*.xml` 根节点不是 `<chartsheet>`，或缺少 `<sheetViews>`/`<drawing>`、子元素乱序、Strict 含旧式元素/属性或属性非法 |
| `INVALID_THREADED_COMMENTS` | `threadedComment` 关系多于一个、目标 Part 缺失、`threadedComment*.xml` 根节点不是 `<ThreadedComments>`，或子元素乱序、GUID/时间/布尔非法或 mention 范围越界 |
| `INVALID_PERSONS` | `person` 关系多于一个、目标 Part 缺失、`person.xml` 根节点不是 `<personList>`，或缺失 `displayName`/`id`、重复 `id` 或 GUID 非法 |
| `INVALID_DRAWING` | `<drawing r:id>` 关系/目标 Part 缺失或类型不是 `drawing`、`drawing*.xml` 根节点不是 `<xdr:wsDr>`，或锚点/对象缺失必填子元素、乱序或属性非法 |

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

新增工作簿或工作表特性（如 `styles.xml`、条件格式、Tables、数据验证、批注与元数据 Part）时，遵循以下单向扩展路径：

1. **先双源调研**：按 `verify-ooxml-rule` 核对 ECMA-376 条款并用真实 Excel 样张实测，客观事实独立落盘到 `docs/research/xlsx/`。
2. **公开命名先 review**：在 `src/parts/<part>/` 按 OOXML 术语拟定 `@public` 类型与字段，经维护者确认后再编码。
3. **1:1 子模块流式落地**：通过 `XmlReader` 逐块实现 Part Model 忠实解析，再在 `src/facade/` 按需叠加跨 Part 语义方法，补齐单测、脱敏真 Excel 集成测试与中英双语 README。
