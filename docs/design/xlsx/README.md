# `@ooxml-inspector/xlsx` 模块总体设计

`@ooxml-inspector/xlsx` 是面向程序化读取、单元测试、评测系统与导出检查的 Excel（`.xlsx` / `.xlsm` / `.xltx`）只读检查单入口包。包内部组合 `@ooxml-inspector/opc`、`@ooxml-inspector/xml`、`@ooxml-inspector/formula` 与 `@ooxml-inspector/drawingml`，以流式解析直出纯数据模型、Part 级按需 `xmlDocument()` 以及忠实 Part Model 与 Facade 分离为组织架构。

- 整体架构：[../architecture.md](../architecture.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- 公式基础包设计：[../formula.md](../formula.md)
- DrawingML 共享层设计：[../drawingml.md](../drawingml.md)
- Facade 专项设计：[facade.md](./facade.md)
- 公式 Facade 专项设计：[formulas.md](./formulas.md)
- 绘图对象 Facade 专项设计：[drawing.md](./drawing.md)
- 样式专项设计：[styles.md](./styles.md)
- [行列句柄](./facade.md#4-行列句柄与样式查询)与[直接声明的样式查询](./styles.md#5-直接声明的样式查询)。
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
2. **省略与容器约定**：
   - XSD 必填属性使用非可选类型。可选标量属性和单个可选子元素省略时默认保留 `undefined`。不同 XML 写法能否统一建模，见 [Part Model 的省略规则](../architecture.md#part-model-的省略规则)。
   - 为建立稀疏索引，现有解析器按顺序推算省略的 `row/@r` 和 `c/@r`。该输入在 Excel 中[未实测](../../research/xlsx/worksheet/cells.md#未实测范围)，不能据此认定声明等价。原始属性可通过 `WorksheetPart.xmlDocument()` 核对。
   - 集合容器元素（如 `<cols>`、`<mergeCells>`、`<numFmts>`、`<fonts>`、`<cellXfs>` 等）省略时返回空数组 `[]`。显式空容器能否接受取决于具体元素。例如 `pivotCaches` 一旦出现就必须包含缓存引用。
3. **子节点保持纯数据，仅未建模扩展回退 `XmlNode`**：`Col`、`Row`、`Cell`、`CellFormula` 等已建模子元素均为纯只读数据，不持有 `XmlNode` 引用，可直接深度比对与序列化；对于 Part 和子元素（如 `CellStyle`、`FutureMetadataBlock`）的 `<extLst>`，已建模扩展以强类型判别联合分支返回并严格校验载荷（如 `DynamicArrayPropertiesExtension`），未建模扩展通过 `XmlReader.readNode()` 无损保留为 `UnknownExtension`（`{ type: 'unknown', uri, node: XmlNode }`，经 `XmlNode.toJSON()` 保证 `JSON.stringify` 无循环引用）。尽管 `sml.xsd` `CT_Extension` 默认 `<xsd:any>` 基数为 `1..1`，真实 Excel 会在同类扩展容器中写出零子元素的自闭合 `<ext uri="..."/>`，因此刻意不对未知 `<ext>` 强校验子元素个数，避免拒收真实工作簿。
4. **统一 Part 级按需 XML Tree（`xmlDocument()`）**：每个 Part 级顶层对象实现 `XmlPartModel`，持有 `path`、`rawPart`，内部保存私有字节快照；首次调用 `xmlDocument()` 时按需解析完整 `XmlDocument` 并缓存，解析失败不缓存。
5. **命名贴近 OOXML**：Part Model 子对象字段直接采用 OOXML 原名（如 `<c>` 的 `t`/`s`/`cm`/`vm`/`ph`/`v`/`is`/`f`，`<row>` 的 `ht`/`s`/`spans`，`<col>` 的 `style`），不人为重命名。

### Facade：高层语义门面（`src/facade/*`）

所有跨 Part 关联、默认值补全与便捷查询均建立在 Part Model 内存对象之上，统一采用 `F*` 前缀命名（`FWorkbook`、`FWorksheet`、`FChartsheet`、`FRange`、`FCell`、`FRow`、`FCol`、`FFormula`、`FDrawingObject` 及六类绘图对象门面、`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、`FNumberFormat`、`FFont`、`FFill`、`FBorder`、`FAlignment`、`FProtection`、`FStyleColor`、`FHyperlink`、`FDataValidation`、`FConditionalFormatting`、`FConditionalFormattingRule`、`FComment`、`FThreadedComment`），Part 级下钻经 `.parts`，元素级下钻经 `.partModel`。完整契约、取舍与反查不变量见 [facade.md](./facade.md)，公式专项见 [formulas.md](./formulas.md)，绘图对象专项见 [drawing.md](./drawing.md)。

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
│   │   ├── shared/                   # RichText / CT_Rst / PhoneticPr、UnknownExtension & readExtLst、修订标识
│   │   ├── workbook/                 # xl/workbook.xml
│   │   ├── shared-strings/           # xl/sharedStrings.xml（忠实保留 <si> 富文本与 <rPh>）
│   │   ├── styles/                   # xl/styles.xml（详设见 styles.md）
│   │   ├── worksheet/                # xl/worksheets/sheet*.xml（按区块拆分为 1:1 子读取器）
│   │   ├── table/                    # xl/tables/table*.xml
│   │   ├── pivot-table/              # xl/pivotTables/pivotTable*.xml
│   │   ├── query-table/              # xl/queryTables/queryTable*.xml
│   │   ├── comments/                 # xl/comments*.xml
│   │   ├── metadata/                 # xl/metadata.xml（含强类型 DynamicArrayPropertiesExtension）
│   │   ├── connections/              # xl/connections.xml
│   │   ├── calc-chain/               # xl/calcChain.xml
│   │   ├── doc-props/                # docProps/app.xml & docProps/custom.xml
│   │   ├── external-links/           # xl/externalLinks/externalLink*.xml
│   │   ├── pivot-cache-definition/   # xl/pivotCache/pivotCacheDefinition*.xml
│   │   ├── pivot-cache-records/      # xl/pivotCache/pivotCacheRecords*.xml
│   │   ├── chartsheet/               # xl/chartsheets/sheet*.xml
│   │   ├── persons/                  # xl/persons/person.xml ([MS-XLSX])
│   │   ├── threaded-comments/        # xl/threadedComments/threadedComment*.xml ([MS-XLSX])
│   │   ├── form-control-properties/  # xl/ctrlProps/ctrlProp*.xml
│   │   ├── slicers/                  # xl/slicers/slicer*.xml
│   │   ├── slicer-cache/             # xl/slicerCaches/slicerCache*.xml
│   │   └── drawing/                  # xl/drawings/drawing*.xml（xdr: 宿主，复用 drawingml）
│   └── facade/                       # Facade: 基于 Part Model 内存对象的高层只读门面（详设见 facade.md）
│       ├── shared/                   # lazy-rel-part.ts、name-match.ts
│       ├── workbook/                 # index.ts (FWorkbook)、rel-loader.ts
│       ├── worksheet/                # index.ts (FWorksheet)、cell.ts、cell-value.ts、formula.ts、row.ts、col.ts、range.ts、data-validation.ts、conditional-formatting.ts、entities.ts、indexes.ts
│       ├── style.ts                  # FStyle、FDeclaredStyle、FNamedStyle、FDifferentialStyle、FAlignment、FProtection 与组件缓存
│       ├── font.ts                   # FFont
│       ├── fill.ts                   # FFill、FGradientFill、FGradientStop
│       ├── border.ts                 # FBorder、FBorderSide
│       ├── color.ts                  # FStyleColor 与样式颜色解析
│       ├── number-format.ts          # FNumberFormat 与通用内建格式表
│       ├── drawing.ts                # FDrawingAnchor、FDrawingObject 与六类绘图对象门面（详设见 drawing.md）
│       └── chartsheet.ts             # FChartsheet 与 ChartsheetParts
└── tests/
    ├── unit/                         # 自构造最小 XML / 合成 ZIP 单测
    ├── integration/                  # 基于真 Excel 样张的集成回归测试
    └── fixtures/                     # 按来源分类的样张与清单 README.md
```

## 3. Part Model 契约与按需加载策略

逐字段类型定义与枚举值以构建产物 `dist/*.d.ts` 与源码为单一事实源，本节聚焦通用基元、`<extLst>` 扩展模式、各 Part 职责边界与按需加载时机。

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

`WorkbookPart.extLst` 按文件顺序返回 `WorkbookExtension`。其中 `calcFeatures` 分支按扩展 URI 忽略大小写匹配，保留 URI 的拼写和每个 `feature` 的 `name`。名称是普通字符串，允许重复。规范正文和 Excel 样张中的名称拼写有差异，故不按枚举过滤或转换大小写。声明的特性不能用来判断工作簿实际使用了哪些函数。两种同名的 `workbookPr` 扩展用 `x14WorkbookPr` 和 `x15WorkbookPr` 区分，字段各不相同，均与标准 `WorkbookPart.workbookPr` 分开；空的属性元素会保留，省略的属性为 `undefined`。

`x14WorkbookPr.defaultImageDpi` 按 XSD 的 `unsignedInt` 读取，保留文件声明的数值。[Excel 重存样张](../../research/xlsx/workbook-properties.md)中出现了 MS-XLSX 正文未列出的 330 和 32767，按正文枚举校验会导致 `openWorkbook()` 拒收这些文件。`accuracyVersion` 同样按无符号整数读取，Excel 也会保留建议值 0 以外的精度版本。`workbookCompatibilityVersion` 记录文件中的兼容版本声明，两个版本号同时存在时，`setVersion` 不能小于 `warnBelowVersion`。

`WorksheetPart.extLst` 返回 `WorksheetExtension` 数组。未识别的 URI 保留为 `UnknownExtension`。当 `type` 为 `sparklineGroups` 时，`X14SparklineGroupsExtension.sparklineGroups` 按文件顺序返回各组。同一集合内的 `xr2:uid` 可全部省略，否则必须齐全且互异。组内颜色复用 `StyleColor`，不解析主题色或补默认值。

`X14Sparkline.sqref` 使用 `XmSqref` 保留单格目标的 `text` 和四个可选布尔属性。Excel 重存可能删除这些属性，省略与显式的 `false` 需要区分。组级 `X14SparklineGroup.f` 是日期轴公式，单条 `X14Sparkline.f` 是数据源公式，两者均可省略。Part Model 保留公式文本，公式所指区域的维度属于 Facade 的语义校验范围。

标准数据验证通过 `WorksheetPart.dataValidations` 读取，x14 规则通过 `WorksheetPart.extLst` 中 `type` 为 `dataValidations` 的扩展读取。两个容器的 `count` 各自保留声明值，省略时为 `undefined`。即使声明值与 `dataValidations.length` 不同，也按文件顺序保留全部规则。`FWorksheet.dataValidations()` 先返回标准规则，再返回各 x14 扩展的规则。`FCell.dataValidations()` 复用其中命中该坐标的 `FDataValidation` 对象。

`DataValidation.uid` 和 `X14DataValidation.uid` 读取规则自身的 `xr:uid`。[一条规则可覆盖多个区域，改动列表来源还可能让规则在两处之间移动](../../research/xlsx/worksheet/hyperlinks-dv-tables.md#数据验证的标识与计数)。因此不按区域拆分或按标识合并规则。标识省略时为 `undefined`，存在时按 `ST_Guid` 校验，首尾仅去除 XML 空白。非法标识在首次读取该工作表时触发 `INVALID_WORKSHEET`。

`X14DataValidation.sqref` 复用 `XmSqref`，允许多个区域。规则按 `type` 和 `operator` 检查公式个数，省略属性时只在检查中使用默认值。公式文本分别保存在 `formula1.f` 和 `formula2.f`，不解析公式所指的区域。对于 `list` 和 `custom`，按 [MS-XLSX 正文](../../research/xlsx/worksheet/x14-data-validations.md) 允许 `x12ac:list` 替代 `formula1`，将其文本单独保存在 `list`。

同一数据条的声明可分布在两处。标准规则的 `CfRule.extLst` 按顺序保留 `cfRuleId`（`x14:id`）和未知扩展。工作表的 `conditionalFormattings` 扩展保留区域、规则属性、公式和 `X14DataBar`。其中 `sqref` 复用 `XmSqref`，`priority` 与 `id` 均可省略。

`X14CfRule.dxf` 保存规则内联的差量格式。省略时为 `undefined`，空元素返回六个分量均为 `undefined` 的 `Dxf`。解析器复用[样式表读取器](styles.md)，不查找标准规则的 `dxfId`，也不按标识或格式内容去重。色阶、数据条、图标集及缺少 `priority` 的规则不得携带内联差量格式。非法分量在加载工作表时抛出 `INVALID_WORKSHEET`，`cause` 保留 `INVALID_STYLES`。

Part Model 按 [MS-XLSX §2.6.30](../../research/xlsx/worksheet/x14-data-bars.md) 检查数据条的阈值、长度和颜色节点的出现条件。默认值只用于局部校验。GUID 是否匹配属于引用语义，失配时也保留两处声明。`FWorksheet.conditionalFormattings()` 先列标准块，再列含独立规则的 x14 块，按 GUID 将补充规则关联到标准规则。`FCell.conditionalFormattings()` 复用命中的块，规则通过 `style()` 按需解析差量格式。

跨表色阶和扩展图标集可独立出现在工作表扩展中。`X14CfRule.f` 保留规则公式，`X14Cfvo.f` 保留阈值文本。`colorScale` 中的 `cfvos` 和 `colors` 按位置对应。`iconSet` 保留首个阈值和自定义图标 `cfIcons` 的原始顺序。`X14Cfvo.gte` 仅用于图标集，省略与显式的 `false` 分开记录。扩展 URI 匹配时忽略大小写并保留原文，读取到规则不能证明 Excel 已应用该规则。

x14 的 XSD 对数量的限制较宽。这里按 [MS-XLSX §2.6.28](../../research/xlsx/worksheet/x14-icon-sets.md) 和 [§2.6.29](../../research/xlsx/worksheet/x14-color-scales.md) 正文校验局部声明。图标集应有 3 至 5 个阈值，自定义时每个阈值对应一个图标。色阶应有 2 或 3 对阈值和颜色。标准规则遵循 ECMA-376，不套用扩展的数量限制。

工作表与表格共用[筛选和排序的扩展规则](../../research/xlsx/worksheet/auto-filter-cf.md#规范)。`AutoFilter`、`FilterColumn` 和 `SortState` 各自按文档顺序保留 `extLst` 中的 `UnknownExtension`，无条目时返回空数组。校验时仍区分省略与显式空列表。即使列表为空，也必须位于自动筛选或排序状态的末尾，在筛选列中则与标准筛选条件互斥。

切片器引用按宿主和扩展 URI 分派，匹配 URI 时忽略大小写，保留原有大小写。工作簿的 `slicerCaches` 分支保留 x14 或 x15 容器的 `namespace`，工作表的 `slicerList` 分支使用 x14 容器。两者都按声明顺序保留 x14 子元素的 `rId`，包括重复项。每个容器至少有一项。引用数量只表示目标 Part 的引用次数，读取时不加载目标。

`DrawingGraphic.slicers` 按声明顺序保留 `a:graphicData` 下的[切片器视图引用](../../research/xlsx/slicer-references.md#绘图中如何指定视图)。以载荷的命名空间识别，保留原始 `name` 与未知扩展。缺少名称、重复扩展列表或扩展缺少 URI 时报告 `INVALID_DRAWING`。读取绘图不加载视图文件，跨 Part 的名称匹配留给 Facade。

`PivotCacheDefinitionPart.extLst` 的 `pivotCacheDefinition` 分支保留 `pivotCacheId` 和四个可选布尔属性。省略时为 `undefined`。切片器缓存使用的 `pivotCacheId` 与工作簿的 `cacheId` 分属不同的声明，跨 Part 的关联检查留给 Facade。

同一列表中的 [`dataSourceClean`](../../research/xlsx/pivot-cache-data-source-clean.md) 分支保留扩展 URI 和布尔声明。Excel 能打开显式假值和空元素，重存时均写为真。为区分输入，省略扩展时没有条目，空元素保留条目且 `value` 为 `undefined`，显式 `0` 或 `false` 为 `false`。已知 URI 下须恰有一个指定命名空间的元素。加载缓存定义时拒绝子元素及不符合布尔词法的非空文本。重开工作簿再保存可以恢复标记而保留旧记录，因此不据此判断数据是否同步。

`PivotTablePart.extLst` 的 `pivotTableDefinition` 分支保留 x14 值行、标签填充、替代文字和模拟分析等属性。字符串按 `ST_Xstring` 解码后按 Unicode 码点检查长度。三个可选子区块只检查直接子元素的命名空间、顺序与基数，编辑、修改和条件格式的内容通过透视表的 `xmlDocument()` 查看。

`pivotTableDefinition16` 分支按文件中的大写首字母保留布局默认值。空的布局声明与扩展缺失可区分。默认设置不能说明现有字段的实际布局，读取时不补值，也不计算显示效果。两处分派与[实测样张](../../research/xlsx/pivot-layout.md)一致，匹配 URI 忽略大小写并保留其拼写。

### 3.2 Part Model 总览与按需加载策略

| OOXML Part | 顶层类型 | 访问入口 | 加载时机与缓存 | 关键范围与边界 |
| --- | --- | --- | --- | --- |
| `xl/workbook.xml` | `WorkbookPart` | `wb.parts.workbook` | `openWorkbook()` 时流式解析；`xmlDocument()` 懒缓存 | 全部 `<sheets>`（含 chartsheet/dialogsheet）、`fileVersion`、`fileSharing`、`workbookPr`、`workbookProtection`、`bookViews`、`externalReferences`、`definedNames`、`calcPr`、`customWorkbookViews`、`pivotCaches`、`extLst` |
| `xl/sharedStrings.xml` | `SharedStringsPart` | `wb.parts.sharedStrings()` | 首次调 `wb.parts.sharedStrings()`、`wb.sharedStrings()` 或 `t="s"` 格访问 `value`/`valueType`/`richText`；`FWorkbook` 缓存 | 忠实保留 `si: RichText[]`（`<r>/<rPr>` 与 `<rPh>/<phoneticPr>`）、`extLst` |
| `xl/styles.xml` | `StylesPart` | `wb.parts.styles()` | 首次调用 `wb.parts.styles()`、工作簿样式查询、`cell.style()` 或通过 `declaredStyle()` 查询显式索引时加载，`FWorkbook` 缓存（失败不缓存） | 10 个样式区块及 `extLst` 中的切片器和时间线样式（详设见 [styles.md](./styles.md)） |
| `xl/worksheets/sheet*.xml` | `WorksheetPart` | `ws.parts.worksheet` | 首次经 `wb.worksheet*()`/`sheet*()`/`activeSheet()`/`table*()` 访问该表；按 `tabIndex` 缓存 `FWorksheet`、按路径复用 Part | 全常用工作表区块（含稀疏 `rows` `Map`、`sheetCalcPr`、视图/自定义视图/模拟分析方案/筛选/合并计算/条件格式/验证/超链接/控件/打印/分页/监视窗口/忽略错误/关系引用）+ `extLst` |
| `xl/tables/table*.xml` | `TablePart` | `ws.parts.tables()` | 首次调 `ws.parts.tables()`、`ws.table*()`、`FCell.table()` 或 `wb.table*()`；按路径复用 Part 并缓存 | 表格属性、`autoFilter`、`sortState`、`tableColumns`、`tableStyleInfo`、`extLst` |
| `xl/queryTables/queryTable*.xml` | `QueryTablePart` | `ws.parts.queryTables()` | 首次调用时解析，按路径复用 | 连接 ID、刷新选项、字段、删除记录、排序与扩展 |
| `xl/pivotTables/pivotTable*.xml` | `PivotTablePart` | `ws.parts.pivotTables()` | 首次调用时按关系顺序解析，按路径复用 Part 并缓存 | 名称、缓存 ID、数据标题、区域、字段、行列轴、值字段汇总、高级筛选（`filters`）、格式区域、样式与扩展 |
| `xl/comments*.xml` | `CommentsPart` | `ws.parts.comments()` | 首次调 `ws.parts.comments()`、`ws.comments()` 或 `FCell.comment()`；按路径复用 Part 并缓存 | `authors`、单格 `commentList`（含富文本 `text`）、`extLst` |
| `xl/metadata.xml` | `MetadataPart` | `wb.parts.metadata()` | 首次调 `wb.parts.metadata()` 或经 `FCell.formula()` 查询携带 `cm > 0` 的数组公式；`FWorkbook` 缓存 | `metadataTypes`、`metadataStrings`、`futureMetadata`（`DynamicArrayPropertiesExtension`）、`cellMetadata`、`valueMetadata`、`extLst` |
| `xl/connections.xml` | `ConnectionsPart` | `wb.parts.connections()` | 首次调用后由 `FWorkbook` 缓存 | 连接列表、文本导入设置与字段、连接的 `extLst` |
| `xl/calcChain.xml` | `CalcChainPart` | `wb.parts.calcChain()` | 首次调 `wb.parts.calcChain()`；`FWorkbook` 缓存 | 至少 1 条 `<c>`（`i` 不做前项继承推断）、`extLst` |
| `docProps/core.xml` | `CoreProperties` | `wb.parts.coreProperties()` | 首次调 `wb.parts.coreProperties()` 或 `rawPackage.coreProperties()`；`Package` 缓存 | 由 `@ooxml-inspector/opc` 解析（ECMA-376 Part 2 §11，无 `<extLst>`） |
| `docProps/app.xml` | `ExtendedPropertiesPart` | `wb.parts.extendedProperties()` | 首次调 `wb.parts.extendedProperties()`；`FWorkbook` 缓存 | 标量属性、`HeadingPairs`、`TitlesOfParts`（无 `<extLst>`） |
| `docProps/custom.xml` | `CustomPropertiesPart` | `wb.parts.customProperties()` | 首次调 `wb.parts.customProperties()`；`FWorkbook` 缓存 | `fmtid`/`pid`（≥ 2 且组合唯一）与全量 `vt:*` 变体（无 `<extLst>`） |
| `xl/externalLinks/externalLink*.xml` | `ExternalLinkPart` | `wb.parts.externalLinks()` | 首次调 `wb.parts.externalLinks()`；`FWorkbook` 缓存 | `externalBook` / `ddeLink` / `oleLink` 互斥主体、`extLst` |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `PivotCacheDefinitionPart` | `wb.parts.pivotCacheDefinition(cacheId)`、`wb.parts.pivotCacheDefinitions()` | 按需解析，同路径复用 | 工作表与合并计算来源、字段与分组、共享项及统计值、计算项、记录关系 ID、扩展 |
| `xl/pivotCache/pivotCacheRecords*.xml` | `PivotCacheRecordsPart` | `wb.parts.pivotCacheRecords(cacheId)` | 按需解析，同路径复用 | 声明计数、记录、内联值、共享项索引、扩展 |
| `xl/slicerCaches/slicerCache*.xml` | `SlicerCacheDefinitionPart` | `wb.parts.slicerCaches()` | 首次调用时按引用顺序读取，同路径复用 | 透视表引用、普通透视表的成员状态与普通表格来源 |
| `xl/chartsheets/sheet*.xml` | `ChartsheetPart` | `cs.parts.chartsheet` | 首次经 `wb.chartsheet*()`/`sheet*()`/`activeSheet()` 访问；按路径复用 Part | `sheetViews` 与 `drawing` 必填、`customSheetViews`、页面设置、Transitional 旧式引用、`extLst` |
| `xl/persons/person.xml` | `PersonsPart` | `wb.parts.persons()` | 首次调 `wb.parts.persons()`、`wb.person()` 或解引用线程批注人员；`FWorkbook` 缓存 | `[MS-XLSX]` 人员目录（`id` 唯一）、`extLst` |
| `xl/threadedComments/threadedComment*.xml` | `ThreadedCommentsPart` | `ws.parts.threadedComments()` | 首次调 `ws.parts.threadedComments()`、`ws.threadedComments()` 或 `FCell.threadedComments()`；按路径复用 Part 并缓存 | `[MS-XLSX]` 线程批注与 `mentions` 范围校验、`extLst` |
| `xl/ctrlProps/ctrlProp*.xml` | `FormControlPropertiesPart` | `ws.parts.formControlProperties(rId)` 或 `ws.parts.formControlProperties()` | 按需沿控件关系加载，按路径复用 Part | 状态、链接公式、列表项和扩展 |
| `xl/slicers/slicer*.xml` | `SlicersPart` | `ws.parts.slicers()` | 首次调用时按声明顺序读取，按路径复用 Part 并缓存 | 视图列表、缓存名称、标题、样式和布局属性 |
| `xl/drawings/drawing*.xml` | `DrawingPart` | `ws.parts.drawing()` / `cs.parts.drawing()` | 首次调 `parts.drawing()`；按路径缓存 | `xdr:` 三类锚点、五类图形对象（并列保留含超链接与创建标识的 `cNvPr` 和[专属非视觉属性](../drawingml.md)）、`contentPart` 引用及 [`mc:AlternateContent` 分支](../../research/xlsx/drawing-alternatives.md)，内部 `a:` 子树委托 `drawingml`。根元素 `CT_Drawing` 无 `<extLst>` |
| `xl/theme/theme*.xml` | `ThemePart` | `wb.parts.theme()` | 首次调用 `wb.parts.theme()` 或通过 `FStyleColor.rgb` 查询主题槽位时加载，由 `FWorkbook` 缓存 | 由 `@ooxml-inspector/drawingml` 提供，含配色方案、字体方案、填充/线条/效果/背景填充样式和 `extLst`（详设见 [../drawingml.md](../drawingml.md)） |
| `xl/charts/chart*.xml` | `ChartPart` | `ws.parts.charts()` / `cs.parts.charts()` | 首次调 `parts.charts()`；按路径缓存 | 按锚点顺序收集各分支的普通图表，由 [`drawingml`](../drawingml.md) 解析 |
| `xl/charts/chartEx*.xml` | `ChartExPart` | `ws.parts.chartExs()` / `cs.parts.chartExs()` | 首次调 `parts.chartExs()`，按路径缓存 | 按锚点顺序收集各分支的[扩展图表](../../research/drawingml/chart-ex.md)，由 [`drawingml`](../drawingml.md) 解析 |
| `xl/charts/style*.xml` | `ChartStylePart` | `wb.parts.chartStyle(chart)` | 首次请求该图表的样式，按目标路径缓存 | 沿普通图表或 ChartEx 的关系读取[样式声明](../../research/drawingml/chart-style.md) |
| `xl/charts/colors*.xml` | `ChartColorStylePart` | `wb.parts.chartColorStyle(chart)` | 首次请求该图表的配色，按目标路径缓存 | 沿普通图表或 ChartEx 的关系读取[配色和变体](../../research/drawingml/chart-color-style.md) |

`WorkbookParts.connections()` 沿工作簿的单条内部关系加载连接，缺少关系时返回 `undefined`。`ConnectionsPart.connections` 按文档顺序保留各项声明。读取时不访问数据源，不刷新查询，也不核对其他 Part 的 `connectionId`。

- `Connection` 按两版 XSD 要求 `id` 和 `refreshedVersion`，包括标记为删除的条目。`xr16:uid` 与查询表共用 `ST_Guid` 校验。ID 按数值判重，已声明的名称按解码后的字符串区分大小写判重。`type` 按无符号整数保留，以覆盖数据模型扩展使用的类型码。名称、类型、刷新间隔等沿用 XSD 的可选性和范围。
- `reconnectionMethod` 按 XSD 的 `unsignedInt` 读取，省略时不补 1。正文列出 1 至 3，[Excel 重存文件](../../research/xlsx/connections.md#边界输入读取与重存)还出现过 4。显式 0 也保留为声明值，读取连接不判断 Excel 能否用该设置重连。
- `textPr` 保留导入模式和全部分隔符声明。分隔符按解码后的单个 Unicode 码点校验。`fileType` 与 `characterSet` 互斥。Transitional 允许 `codePage` 与其中任一项并存。虽然正文要求在文件类型和代码页之间择一，Excel 重存时会保留两者。Strict 禁止 `codePage`。读取器不选择编码，不查询字符集注册表。`textFields.count` 与实际字段数分别保留，省略的起始位置保持 `undefined`。
- 连接下的 `dbPr`、`olapPr`、`webPr` 与 `parameters` 仅校验出现位置与次数，内容可通过 `xmlDocument()` 查看。`extLst` 中的扩展按 `UnknownExtension` 保留。

`WorksheetPart.controls` 按文档顺序保留 `WorksheetControlEntry`，缺失时为空数组。`type` 为 `control` 时读取控件自身的 `shapeId`、`rId`、名称和可选 `controlPr`。`controlPr.rId` 单独保存。锚点沿用 `DrawingMarker` 坐标，另保留端点的 `namespace`，便于区分 Excel 与 Schema 的写法。工作表解析不加载控件属性文件，不执行宏或解析链接单元格。

[控件名称的重存结果](../../research/xlsx/worksheet/controls.md#边界输入读取与重存)与 Office 的名称长度和唯一性限制不同，按 XSD 保留长名称和重名。形状编号读为必填的无符号整数，列表按声明顺序读取。编号与引用对象的对应关系及 Office 可处理的最大控件数不作为拒收工作表的条件。

`type` 为 `alternateContent` 时，`scope` 区分包裹列表的 `controls` 和包裹条目的 `control`。各个 `choices` 及可选 `fallback` 都有自己的 `controls`，只保留相关声明。`requires` 保留原文，`requiresNamespaces` 按当前 `Choice` 处的绑定列出 URI，顺序和重复项与前缀列表一致。读取器不选择生效分支。控件分支的前缀未绑定、控件或列表直接放在 `AlternateContent` 下时抛出 `INVALID_WORKSHEET`。工作表根部和控件列表的兼容性分支最多下钻 32 层。

`ws.parts.formControlProperties(rId)` 只沿当前工作表声明的 `control.rId` 加载指定的 `ctrlProp`。未声明或指向嵌入控件持久化文件时返回 `undefined`。无参调用按声明顺序遍历所有选择和回退分支，跳过嵌入控件持久化关系，保留重复引用的位置。没有表单属性时返回空数组。全部成功后才缓存数组，一个坏目标不会妨碍单独读取其他控件。

`FormControlPropertiesPart` 保留显式属性、可选的 `itemLst` 和两级扩展。`dropLines`、`inc`、`max`、`min` 和 `page` 按 XSD 的无符号整数读取。Excel 重存时可保留大于正文上限 30000 的声明。公式与内联项可以并存，读取时不选择数据来源，也不核对索引与来源区域的大小。按 [Excel 实测](../../research/xlsx/form-control-properties.md)，列表框省略 `seltype` 也能保留 `multiSel`。滚动条上的 `multiSel` 和 `itemLst` 重存时会消失。为检查原文件，读取时分别校验索引词法和列表结构，不按控件类型或选择方式丢弃声明。空串与省略分开保留。`sel` 和 `multiSel` 可同时出现，分别保留。

[自定义视图](../../research/xlsx/custom-views.md)与当前窗口和页签的视图分开读取。同一集合内的 GUID 必须唯一。各 Part 按文件顺序返回视图，跨 Part 的 GUID 对应关系和 `activeSheetId` 指向的页签留给 Facade 检查。

- `WorkbookPart.customWorkbookViews` 保存名称、窗口设置和作用范围开关。按 MS-OI29500 保留窗口宽高的省略状态。
- `WorksheetPart.customSheetViews` 保存窗格、选区、分页、打印与筛选声明。工作簿和普通工作表省略自定义视图集合时返回空数组，显式容器至少含一项。
- `ChartsheetPart.customSheetViews` 使用图表工作表的页面设置。此处容器允许为空，空容器返回空数组，省略返回 `undefined`。

两类页签的 `customSheetView.scale` 都按 XSD 的 `unsignedInt` 读取，保留显式的 0。[Excel 重存结果](../../research/xlsx/custom-views.md#边界输入读取与重存)包含 9 和 401，因此不按正文的 10 至 400 拒收视图。

[工作簿视图](../../research/xlsx/workbook-view-uid.md)按文件顺序保留在 `WorkbookPart.bookViews`。`WorkbookView.uid` 读取 `xr2:uid`，省略时为 `undefined`。打开工作簿时逐项校验 `ST_Guid`，非法值抛出 `INVALID_WORKBOOK`。视图之间不检查标识是否齐全或互异。`SheetView.workbookViewId` 仍保留文件中的数字索引。

`WorksheetPart`、`TablePart`、`AutoFilter` 和 `CellStyle` 的 `uid` 读取各自的 `xr:uid`，`TableColumn.uid` 读取 `xr3:uid`，省略时为 `undefined`。[复制工作表后](../../research/xlsx/revision-uids.md)，自动筛选可能保留原标识而表格已更换标识。因此只校验各自的 GUID 格式，不用所属对象的标识补值，也不要求二者相等。

`Hyperlink.uid` 读取每条工作表超链接的 `xr:uid`，省略时为 `undefined`。[删除其他链接后，关系编号可能变化而标识保持不变](../../research/xlsx/worksheet/hyperlinks-dv-tables.md#超链接的标识与关系编号)。读取器按文件顺序保留各条声明，不从 `rId`、地址或工作表标识推导 `uid`。首次加载工作表时，非法 `ST_Guid` 触发 `INVALID_WORKSHEET`。关系是否存在、类型是否正确由 Facade 在查询超链接时检查。

工作表的[合并计算](../../research/xlsx/worksheet/data-consolidate.md)由 `WorksheetPart.dataConsolidate` 保留。首列标签的 `startLabels` 和 `leftLabels` 分开读取，便于对照重存前后的声明。`dataRefs.count` 是声明值，`dataRefs.items` 按文件顺序保留名称或工作表与区域的组合。读取工作表时校验组合与坐标，保留外部关系 ID，不解析来源或计算汇总值。

工作表的[模拟分析方案](../../research/xlsx/worksheet/scenarios.md)由 `WorksheetPart.scenarios` 保留，省略时为 `undefined`。`items` 按文件顺序列出方案，`current` 和 `show` 保留从零开始的索引。`sqref` 指向摘要结果区域，显式空列表保留原文。每个方案的 `count` 是声明值，`inputCells` 逐项保留可变单元格及其输入文本。读取时校验同表内解码后的方案名称是否完全重复，不检查索引指向、套用格式、推断保护效果或执行方案。

`WorksheetPart.sheetCalcPr` 和 `WorkbookPart.calcPr` 分别保留各自的 `fullCalcOnLoad`。省略 `sheetCalcPr` 时返回 `undefined`，空元素保留为属性未声明的对象。工作表读取器只检查该元素的位置、基数、SpreadsheetML 子元素与布尔属性。读取公式值时沿用文件缓存，不合并两处标志、判定缓存是否过期或执行重算。

`WorksheetPart.cellWatches` 按文件顺序返回 `CellWatch` 数组，容器省略时返回空数组。显式容器至少有一项。`r` 沿用单格 A1 解析规则，保留地址原文和重复项。[Excel 重存](../../research/xlsx/worksheet/cell-watches.md)可能改变大小写、合并重复项。监视地址可以在 `dimension` 外，读取时不检查目标是否存在，也不扩展稀疏行列索引。

[查询表](../../research/xlsx/query-table.md)有两条关联路径。`WorksheetParts.queryTables()` 先按工作表关系顺序读取直接目标，再按 `tableParts` 引用顺序检查各表格的关系文件，无需解析表格正文。每个表格至多关联一个查询表。重复引用保留位置，同路径复用实例。全部成功才缓存结果数组，无关联时返回空数组。

`QueryTablePart` 将 `connectionId` 读为整数，`uid` 读取 `xr16:uid` 并按 `ST_Guid` 校验（首尾仅去除 XML 空白）。读取时不访问连接、刷新数据或解析名称所指范围。`queryTableRefresh` 存在时，`queryTableFields.fields` 可以为空，`queryTableDeletedFields` 一旦声明就必须有删除记录。两个集合的 `count` 独立于数组长度。字段 ID 和解码后的已声明名称各自唯一，按原大小写比较。排序复用 `SortState`。

数值类型遵循 ECMA-376。Office 的长度、数值上限和分配下一个字段 ID 的规则不作为拒收条件。按 MS-OI29500 校验后台刷新和字段绑定的局部开关组合，校验使用的默认值不写入模型。

`WorksheetParts.pivotTables()` 按工作表关系文件中的顺序读取 `pivotTable` 内部目标。重复引用保留位置，同路径复用同一实例。无此类关系时返回空数组，全部解析成功后才缓存数组。读取定义时保留 `cacheId`，不加载缓存或检查跨 Part 一致性。`PivotLocation.ref` 保留声明的区域原文，不根据报表筛选项扩大区域。省略的 `rowPageCount` 和 `colPageCount` 为 `undefined`。未建模的格式、排序范围和层次结构可通过 `xmlDocument()` 查看。

`PivotTablePart` 的字段集合用 `fields`、项目集合用 `items` 保存文件顺序，声明的 `count` 独立保留。集合省略时为 `undefined`，显式集合至少含一项。轴项目的 `x` 用数组区分无 `x`、空 `<x/>` 与显式 `<x v="0"/>`。多个值字段可引用同一 `fld`。解析器保留有符号的轴索引和省略的汇总方式，不展开重复项目或计算汇总值。

`PivotTablePart.filters` 只表示高级筛选。省略时为 `undefined`，空容器保留空数组。外层 `filters.filters` 按文件顺序保存规则，独立保留 `count`、`evalOrder` 和省略的 `iMeasureFld`。每条规则的 `autoFilter` 复用工作表自动筛选模型。重复的规则 ID、非法规则属性或子元素顺序导致 `INVALID_PIVOT_TABLE`，内层非法区域沿用 `INVALID_CELL_REF`。字段索引的有效性留给 Facade。详见[高级筛选实测](../../research/xlsx/pivot-filters.md)。

`PivotFilter.extLst` 按文件顺序保留 `PivotFilterExtension`。按 URI 忽略大小写识别[整日筛选扩展](../../research/xlsx/pivot-filters.md#整日筛选)，保留原大小写，其他 URI 仍返回 `UnknownExtension`。已知扩展必须恰有一个 `x15:pivotFilter`，`X15PivotFilterExtension.useWholeDay` 必填。没有扩展时不补 `false`。Part 层校验当前筛选类型能否开启该属性，不改写 `autoFilter` 的日期上界。关联时间线缓存后的约束留给 Facade。

工作簿的[文件共享设置](../../research/xlsx/file-sharing.md)由 `WorkbookPart.fileSharing` 保留。省略元素返回 `undefined`，空元素返回各属性均为 `undefined` 的 `FileSharing`。只读建议、用户名和修改密码验证属性分别读取。旧式 `reservationPassword` 仅限 Transitional，保留十六进制大小写。`hashValue` 和 `saltValue` 与工作簿保护沿用相同的 Base64 词法校验，移除 XML 空白。读取时不要求成组出现，不验证密码，也不推断实际打开模式或编辑权限。

`PivotTablePart` 的 `formats`、`conditionalFormats`、`chartFormats` 依次保存普通格式、条件格式和透视图格式。三者和区域内的 `references` 省略时为 `undefined`，出现时至少有一项。`PivotFormat` 和 `PivotChartFormat` 各有一个 `pivotArea`。`PivotConditionalFormat` 必须带 `pivotAreas`，其中可以没有区域。上述列表均用 `{ count, items }` 分别保留声明计数和有序条目，省略的计数不由条目数补齐。

`PivotArea.field` 保留有符号值（最小为 -2），`PivotAreaReference.field` 保留无符号值（含 4294967294）。引用中的 `x` 按顺序保存 `{ v }`，没有子项时为空数组。解析器不核对字段、差量格式、工作表条件格式或图表中的引用目标。`PivotChartFormat.format` 只保留文件中的索引。

省略的属性保留为 `undefined`。仅在校验局部约束时考虑默认值。`dataOnly`（默认真）与 `labelOnly` 不能同时为真。`cacheIndex` 为真时，显式 `fieldPosition` 必须小于 256。条件格式的 `scope` 为 `selection`（默认）或 `data` 时，显式 `type` 只允许 `all` 或 `none`。区域类型 `topEnd` 和 Transitional 特有的 `topRight` 保留原写法。普通格式的 `action` 接受标准允许的 `drill` 和 `formula`，不执行动作。

`WorkbookPart.pivotCaches` 按声明顺序返回 `PivotCacheRef` 数组。省略容器时返回空数组，显式容器至少要有一项。`cacheId` 在工作簿内按数值唯一，可为零。Excel 重存时可能重新分配 ID。定位缓存定义需使用该文件中声明的关系 ID（`rId`）。读取工作簿时只解析引用，不加载缓存定义或记录。

`WorkbookParts.pivotCacheDefinition(cacheId)` 只加载命中的定义，未声明该 ID 时返回 `undefined`。`pivotCacheDefinitions()` 按引用顺序返回全部定义，保留重复路径的位置。两个入口按 Part 路径复用成功结果，批量数组在全部成功后缓存。定义的 `rId` 属于定义自己的关系表，两个入口都不读取缓存记录。

`WorkbookParts.pivotCacheRecords(cacheId)` 从命中的定义沿 `rId` 查找记录。未声明该缓存或定义未指定记录关系时返回 `undefined`。存在记录 Part 时一次读取全部 `records`，结果按路径缓存。零条记录时 `records` 为空数组，根节点的 `count`、定义的 `recordCount` 和实际数组长度各自保留。

每条记录的 `items` 按字段顺序保留。内联值沿用共享项解析规则，日期时间去除首尾空白后保留为字符串。`r/x` 的 `v` 是必填无符号共享项索引，内联值子元素 `x` 的 `v` 是可省略的有符号成员属性索引。记录解析器不解引用共享项，也不跨 Part 检查索引范围或字段数。

`PivotCacheSource.consolidation` 保留多区域透视缓存的合并计算来源。`pages.fields` 中每个字段的 `items` 保留重复名称。页项索引对应来源列表，不能用缓存字段的共享项替代。`rangeSets.ranges` 按顺序保留来源、关系 ID 和四个可选索引。省略的 `autoPage` 和计数均为 `undefined`。

来源类型为 `consolidation` 时按 Office 要求检查同名子元素。该子元素也只接受在此类型下出现，以免两种来源声明矛盾。普通工作表来源仍允许省略子元素。`rangeSet` 的名称和区域互斥，区域沿用工作表来源的 A1 校验并保留原文。名称和表名按 XSD 读取，不套用 Office 的额外长度与字符限制。页项索引、关系和名称能否解析留给 Facade。

`cacheFields.fields` 按顺序存放 `PivotCacheField`。字段的 `sharedItems` 缺失时为 `undefined`，存在时由 `PivotSharedItems` 分开保存声明的统计值和 `items`。`PivotSharedItem` 按元素名区分六类值，`PivotSharedItemFormatting` 描述其中四类可携带的格式和元组。两个容器的 `count` 均取自文件。缓存层次等未建模的子树从 `xmlDocument()` 读取。

`PivotCacheField.fieldGroup` 缺失时为 `undefined`。`PivotFieldGroup` 保留父字段索引 `par` 和基字段索引 `base`，允许只声明父字段。`rangePr` 用 `PivotRangePr` 保存原有单位、步长、边界和自动取值标志，不填默认值。`discretePr.x` 按文件顺序保留分组项索引，`groupItems.items` 复用六类 `PivotSharedItem`。两处 `count` 与实际长度分开保存。

按[Office 对字段分组的约束](../../research/xlsx/pivot-field-groups.md#规范)，范围与离散分组互斥，出现任一种就要求非空分组项。省略 `groupBy` 时按 `range` 校验，不允许同时声明 `par`。解析器检查步长、边界类型与顺序。数值步长须为正数，日期步长须为正整数。[Excel 重存的月份步长](../../research/xlsx/pivot-field-groups.md#边界输入读取与重存)可达 32768 和 32769，因此按 XSD 的 `double` 读取，不要求日期步长小于 MS-OI29500 指定的 32768。日期顺序仅比较两端均为四位公元年份、且同时带或同时省略时区的声明，保留原始日期时间文本。字段引用、映射长度、索引有效性和省略边界的推算留给 Facade。

`PivotCacheDefinitionPart.calculatedItems` 省略时为 `undefined`，出现时用 `{ count, items }` 分开保留声明计数和至少一个 `PivotCalculatedItem`。每项与透视表格式共用 `PivotArea`，区域错误按所在 Part 报告。Excel 可单独写出区域引用的字段，因此计算项自身的 `field` 省略时不从引用补齐。`formula` 按 `ST_Xstring` 解码，保留公式写法，不校验公式语法、解析索引或求值。

`ws.parts.slicers()` 沿工作表的 `slicerList` 读取视图文件，未声明时返回空数组。重复引用保留位置，全部解析成功后缓存数组。每份 `SlicersPart.slicers` 至少包含一个视图。同一文件内的 `xr10:uid` 要么全部省略，要么齐全且互异。可选属性按声明保留，省略时为 `undefined`。工作簿范围的名称和 UID 唯一性、缓存与样式引用、OLAP 层级有效性属于跨 Part 语义检查。

`DrawingPart.anchors` 按文件顺序保留 `DrawingAnchorEntry`。直接锚点沿用 `DrawingAnchor` 的三种类型。`type` 为 `alternateContent` 时，`DrawingAnchorAlternateContent` 的各个 `choices`（`DrawingAnchorAlternateContentChoice`）和可选 `fallback`（`DrawingAnchorAlternateContentFallback`）分别持有自己的 `anchors`，可以为空或继续嵌套。锚点和组合图形内部的 `DrawingAlternateContentObject` 则在每个分支的 `objects` 中保留绘图对象。

两种位置遵循 [MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定)。读取器在每个 `Choice` 上保留 `requires` 原文及按当前作用域解析的 `requiresNamespaces`，区分缺失与空回退，校验所有已识别分支。宿主 `xdr:*` 元素不能直接放在 `mc:AlternateContent` 下。组合图形内经分支包裹的 `contentPart` 仍然非法。顶层分支、对象分支及组合图形共用 32 层嵌套上限。`parts.charts()` 与 `parts.chartExs()` 依次遍历每个锚点条目及其对象，遇到分支时先按顺序遍历全部选择，再遍历回退，保留重复引用。

`<a:graphicData>` 中的 `cx:chart` 在 `DrawingGraphic.chartExRId` 上保留关系 ID（可经 `drawing.rawPart.resolveRel()` 定位目标），`c:chart` 与 `cx:chart` 均拒绝重复声明。

`wb.parts.slicerCaches()` 仅读取工作簿扩展列出的缓存。未声明返回空数组，重复引用保留位置，全部成功后缓存数组。读取缓存与读取工作表视图相互独立。

`data` 省略时为 `undefined`。普通透视表的 `tabular` 分支保留声明计数、成员顺序和索引 `x`，分别读取选中标记 `s` 与无数据标记 `nd`。不补默认值，不解析指向的缓存字段。普通表格的来源见 `extLst` 中的 `tableSlicerCache` 分支。`olap` 只标记数据来源，层级与成员可从 `xmlDocument()` 查询。

纯函数辅助：`richTextToPlainText(rt)`、`drawingTextBodyToPlainText(textBody)`、`resolveCellValue(cell, sharedStrings?, partPath?)`。

## 4. 错误边界（`XlsxError` 与下层错误透出）

- 底层 ZIP/OPC 错误（`OpcError`）、XML 语法/UTF-8 错误（`XmlError`）以及 `wb.parts.theme()`（`INVALID_THEME`）与 `parts.charts()`、`parts.chartExs()`、`wb.parts.chartStyle(chart)`、`wb.parts.chartColorStyle(chart)`（`INVALID_CHART`）触发的 `DrawingMlError` 原样透出（`DrawingMlError` 由本包重导出）。
- `ws.parts.drawing()` / `cs.parts.drawing()` 内部遇到 `DrawingMlError` 时，统一包装为 `XlsxError('INVALID_DRAWING', ..., { path, cause })`。
- SpreadsheetML 领域结构与 Facade 参数错误抛出 `XlsxError`：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `INVALID_WORKBOOK` | 工作簿自定义视图非法，`fileSharing` 重复、位置或结构非法、属性词法错误或 Strict 声明旧式验证值，`workbook.xml` 根节点、`<sheet>` 必填属性或枚举值不合法，工作簿视图的 `xr2:uid` 非法，`pivotCaches` 为空或重复、子元素结构非法、`cacheId` 缺失、非法或重复、`r:id` 缺失或为空，切片器缓存引用、计算特性、工作簿属性或兼容版本扩展非法，或向 `definedName()`/`definedNames()` 传入不属于当前工作簿的 `FSheet` 实例 |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的 worksheet Part 不存在 |
| `INVALID_SHARED_STRINGS` | `sharedStrings` 关系存在但目标 Part 缺失，或根节点不是 `<sst>` |
| `INVALID_SHARED_STRING_INDEX` | Facade 解引用 `t="s"`（`value`/`valueType`/`richText`）时索引非合法非负整数、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_WORKSHEET` | 控件、锚点、控件兼容性分支或工作表自定义视图非法，`sheetCalcPr` 或 `cellWatches` 位置、结构或属性非法，合并计算结构或属性非法、模拟分析方案结构、属性非法或名称重复，切片器引用、迷你图、条件格式或 x14 数据验证扩展结构或属性非法（含数据验证缺少 `xm:sqref`），工作表、自动筛选、超链接或数据验证的 `xr:uid` 非法，或工作表 XML 根节点不是 `<worksheet>`，表级/行列/单元格标准属性缺失必填项或格式非法，或 `<hyperlink r:id>` 关系缺失/类型非 `hyperlink` |
| `INVALID_CELL_REF` | 自定义视图的 `topLeftCell` 不是单个坐标，透视表高级筛选的内层 `autoFilter` 含非法区域，模拟分析方案的 `sqref` 或 `inputCells@r` 引用格式非法，x14 数据验证或条件格式的 `xm:sqref` 含非法区域，迷你图的 `xm:sqref` 未指向单个单元格，或 `<row r>`、`<c r>`、`<dimension ref>`、`<dataRef ref>`、`<mergeCell ref>`、非空的 `<cellWatch r>` 或 Facade 坐标/范围调用（`ws.cell()` / `ws.range()` / `ws.row()` / `ws.col()` / `range.contains()`）传入非法坐标或起止倒置范围 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、类型枚举或公式属性不合法 |
| `INVALID_FORMULA` | [Facade 查询共享公式](./formulas.md#32-共享公式shared与-si-偏移展开)时遇到缺 `si`、孤儿 `si`、重复 `si` 主格、主格缺正文、主格或从属格越界、从属格先于主格，或展开阶段主格公式语法触发 `FormulaError`（保留于 `cause`） |
| `INVALID_STYLES` | `styles` 关系目标 Part 缺失、`styles.xml` 根节点不是 `<styleSheet>`，样式记录缺失必填项或格式非法，或[坐标样式](./styles.md#6-单元格坐标样式)、[直接引用查询](./styles.md#52-查询边界与错误时机)、[命名样式查找与反查](./styles.md#8-命名样式查询)或[字体颜色查询](./styles.md#11-字体与颜色)出现损坏引用或歧义 |
| `INVALID_TABLE` | `<tablePart r:id>` 关系/目标 Part 缺失、`table*.xml` 根节点不是 `<table>`，或表格定义缺失必填项、子元素乱序、修订标识（`xr:uid` / `xr3:uid`）或属性非法 |
| `INVALID_QUERY_TABLE` | 查询表目标缺失、指向外部、同一表格关联不同查询表，或查询表声明结构、字段唯一性、修订标识（`xr16:uid`）、属性类型或开关组合非法。表格目标损坏沿用 `INVALID_TABLE`，排序地址非法沿用 `INVALID_CELL_REF` |
| `INVALID_PIVOT_TABLE` | 透视表关系指向外部或缺失的目标，定义根元素、顶层子元素顺序或基数、必填属性、`location`、字段、轴项目、样式、高级筛选规则、格式区域或定义扩展声明非法 |
| `INVALID_COMMENTS` | `comments` 关系多于一个、目标 Part 缺失、`comments*.xml` 根节点不是 `<comments>`，缺少 `<authors>`/`<commentList>`/`<text>`、属性非法，或 [Facade 查询批注](./facade.md#22-工作表区域与单元格srcfacadeworksheet)时作者索引越界 |
| `INVALID_METADATA` | `sheetMetadata` 关系多于一个、目标 Part 缺失、`metadata.xml` 根节点不是 `<metadata>`，或子区块乱序、缺失必填项、已知扩展载荷非法，或经 `FCell.formula()` 解引用数组公式 `cm` 时缺失 `xl/metadata.xml` 或索引越界 |
| `INVALID_CONNECTIONS` | 工作簿的 `connections` 关系重复、目标在包外或缺失，连接集合为空，连接 ID 或已声明名称重复，已建模的属性、子元素顺序或基数非法 |
| `INVALID_CALC_CHAIN` | `calcChain` 关系多于一个、目标 Part 缺失、`calcChain.xml` 根节点不是 `<calcChain>`，或为空、子元素乱序或属性非法 |
| `INVALID_EXTENDED_PROPERTIES` | `extended-properties` 关系多于一个、目标 Part 缺失、`docProps/app.xml` 根节点不是 `<Properties>`，或重复/未知子元素、变体向量或标量值非法 |
| `INVALID_CUSTOM_PROPERTIES` | `custom-properties` 关系多于一个、目标 Part 缺失、`docProps/custom.xml` 根节点不是 `<Properties>`，或 `<property>` 缺失必填项、`pid < 2`、重复 `(fmtid, pid)` 或变体值非法 |
| `INVALID_EXTERNAL_LINK` | `<externalReference r:id>` 关系/目标 Part 缺失或类型不是 `externalLink`、`externalLink*.xml` 根节点不是 `<externalLink>`，或子区块冲突/乱序、必填属性缺失或属性非法 |
| `INVALID_PIVOT_CACHE_DEFINITION` | 按需读取时，定义关系缺失、类型错误、指向外部或目标不存在，或定义中的区块顺序、必填项、已解析属性值、字段分组或 已知透视缓存扩展不合法 |
| `INVALID_PIVOT_CACHE_RECORDS` | 定义声明的记录关系缺失、类型错误、指向外部或目标不存在，或记录结构、必填项、已解析属性值不合法 |
| `INVALID_CHARTSHEET` | 图表工作表自定义视图非法，或 `<sheet r:id>` 对应的 `chartsheet` 目标 Part 缺失、`chartsheets/sheet*.xml` 根节点不是 `<chartsheet>`，或缺少 `<sheetViews>`/`<drawing>`、子元素乱序、Strict 含旧式元素/属性或属性非法 |
| `INVALID_THREADED_COMMENTS` | `threadedComment` 关系多于一个、目标 Part 缺失、`threadedComment*.xml` 根节点不是 `<ThreadedComments>`，或子元素乱序、GUID/时间/布尔非法或 mention 范围越界 |
| `INVALID_PERSONS` | `person` 关系多于一个、目标 Part 缺失、`person.xml` 根节点不是 `<personList>`，或缺失 `displayName`/`id`、重复 `id` 或 GUID 非法 |
| `INVALID_FORM_CONTROL_PROPERTIES` | 控件关系缺失或类型不符、`ctrlProp` 指向外部或目标不存在，属性文件根元素、子元素或属性非法 |
| `INVALID_SLICERS` | 工作表的视图关系缺失、类型不符、指向外部或目标不存在，视图集合或属性非法 |
| `INVALID_SLICER_CACHE` | 工作簿中声明的切片器缓存关系无效、目标缺失，或已建模的缓存声明非法 |
| `INVALID_DRAWING` | `<drawing r:id>` 关系/目标 Part 缺失或类型不是 `drawing`、`drawing*.xml` 根节点不是 `<xdr:wsDr>`，或锚点/对象结构与内嵌 DrawingML 校验失败 |

## 5. 解析规则实测依据索引

每条 OOXML / Excel 行为规则的规范条款与真实 Microsoft Excel 实测结论独立沉淀在 `docs/research/xlsx/`（与代码设计解耦）：

1. [workbook.md](../../research/xlsx/workbook.md)：工作簿定位、Strict/Transitional 命名空间与关系 URI、`<sheets>` 顺序与 `chartsheet` 过滤、`state` 枚举、`date1904`；
    [文件共享设置](../../research/xlsx/file-sharing.md) 记录只读建议和修改密码在两种保存方式下的写出与重存结果。
    [工作簿属性扩展](../../research/xlsx/workbook-properties.md) 记录两种同名属性扩展和兼容版本的重存结果。
    [计算特性](../../research/xlsx/calculation-features.md) 记录无公式工作簿的声明及名称大小写对重存结果的影响。
    [pivot-caches.md](../../research/xlsx/pivot-caches.md) 记录工作簿与透视表如何引用共享缓存，以及 Excel 重存时缓存 ID 的变化。
    [透视缓存定义、字段和共享项](../../research/xlsx/pivot-cache-definition.md) 记录未保存源记录时的声明计数及共享项的取值边界。
    [透视缓存字段分组](../../research/xlsx/pivot-field-groups.md) 记录离散映射、日期与数值边界，以及缺失分组项时的打开结果。
    [合并计算来源](../../research/xlsx/pivot-consolidation.md) 记录来源区域、页项索引和同名标签。
    [透视缓存计算项](../../research/xlsx/pivot-calculated-items.md) 对照计算项与区域引用的字段声明，以及重存前后的公式写法。
    [透视缓存同步声明](../../research/xlsx/pivot-cache-data-source-clean.md) 对比修改、重开和刷新后的标记与缓存记录。
    [透视缓存记录、共享索引与重算](../../research/xlsx/pivot-cache-records.md) 记录修改共享索引后的汇总变化和日期序列号边界。
    [切片器引用](../../research/xlsx/slicer-references.md) 记录工作簿与工作表的扩展 URI 及透视缓存标识。
    [切片器视图](../../research/xlsx/slicers.md) 记录同一文件内的多个视图与显示属性重存结果。
    [切片器缓存](../../research/xlsx/slicer-cache.md) 记录透视项筛选、排序与普通表格来源。
2. [shared-strings.md](../../research/xlsx/shared-strings.md)：`sharedStrings.xml` 可选性、`<t>`/`<r><t>` 拼接、`<rPh>` 排除与 `ST_Xstring`（`_xHHHH_`）解码；
3. [worksheet/cells.md](../../research/xlsx/worksheet/cells.md)：`<sheetData>` 稀疏结构、标准单元格 `t` 类型（`n`/`s`/`inlineStr`/`str`/`b`/`e`/`d`）与样式索引 `s`；
4. [worksheet/formulas.md](../../research/xlsx/worksheet/formulas.md)：公式 `<f>` 类型枚举、共享公式主/从格、多格数组公式及缓存 `<v>`；
    [工作表计算属性与旧缓存](../../research/xlsx/worksheet/sheet-calc-pr.md) 对照加载时的重算声明和重存后的公式缓存。
5. [worksheet/dimension.md](../../research/xlsx/worksheet/dimension.md)：`<dimension ref>` 的可选性、单格与矩形范围写法、与 `<sheetData>` 失配时的保真语义；
6. [worksheet/merge-cells.md](../../research/xlsx/worksheet/merge-cells.md)：`<mergeCells>` / `<mergeCell ref>` 顺序、省略/失配 `count` 处理；
7. [worksheet/sheet-format-pr.md](../../research/xlsx/worksheet/sheet-format-pr.md)：`<sheetFormatPr>` 默认行高/列宽、`zeroHeight` 与大纲最大层级；
8. [worksheet/cols.md](../../research/xlsx/worksheet/cols.md)：多 `<cols>` 块、`<col min/max>` 区间、列宽与列级属性；
9. [worksheet/rows.md](../../research/xlsx/worksheet/rows.md)：`<row>` 行高与 `customHeight` 交互、隐藏、整行样式与无单元格空行；
10. [styles/overview.md](../../research/xlsx/styles/overview.md)、[num-fmts.md](../../research/xlsx/styles/num-fmts.md)、[colors.md](../../research/xlsx/styles/colors.md)、[fonts.md](../../research/xlsx/styles/fonts.md)、[fills.md](../../research/xlsx/styles/fills.md)、[borders.md](../../research/xlsx/styles/borders.md)、[xfs.md](../../research/xlsx/styles/xfs.md)、[dxfs-table-styles.md](../../research/xlsx/styles/dxfs-table-styles.md)：`styles.xml`（`<styleSheet>`）10 个样式区块的规范条款与 Excel 实测记录。
    [切片器与时间线样式](../../research/xlsx/styles/slicer-timeline-styles.md) 记录样式表根级扩展、默认样式名与视图样式的区别。
11. [defined-names.md](../../research/xlsx/defined-names.md)：`<definedNames>` / `<definedName>` 工作簿级与表级局部命名定义；
12. [worksheet/views-and-page.md](../../research/xlsx/worksheet/views-and-page.md)：`<sheetPr>`、`<sheetViews>`（冻结/拆分窗格与选区）、`<pageMargins>` 与 `<pageSetup>`；
    [custom-views.md](../../research/xlsx/custom-views.md) 记录工作簿、工作表和图表工作表的自定义视图与重存顺序。
13. [worksheet/hyperlinks-dv-tables.md](../../research/xlsx/worksheet/hyperlinks-dv-tables.md)：`<hyperlinks>`、`<dataValidations>` 与 `<tableParts>`；
    [worksheet/x14-data-validations.md](../../research/xlsx/worksheet/x14-data-validations.md) 记录跨表验证与扩展规则的重存结果。
14. [worksheet/auto-filter-cf.md](../../research/xlsx/worksheet/auto-filter-cf.md)：`<autoFilter>`（列筛选与 `<sortState>`）与 `<conditionalFormatting>`（`<cfRule>`、色阶、数据条与图标集）；
    [worksheet/x14-data-bars.md](../../research/xlsx/worksheet/x14-data-bars.md) 记录数据条的两处声明及 GUID 失配时的重存结果。
    [x14 图标集](../../research/xlsx/worksheet/x14-icon-sets.md)与 [x14 色阶](../../research/xlsx/worksheet/x14-color-scales.md)记录自定义图标和跨表公式的写出位置。
    [跨表条件格式中的内联差量格式](../../research/xlsx/worksheet/x14-differential-formats.md) 对照标准规则的样式索引和 x14 规则直接携带的格式。
15. [table.md](../../research/xlsx/table.md)：`xl/tables/table*.xml`（`<table>`、`<tableColumns>` 与 `<tableStyleInfo>`）；
    [工作表、表格、表列和自动筛选的标识](../../research/xlsx/revision-uids.md) 记录改名、复制和重存前后的标识变化。
    [查询表](../../research/xlsx/query-table.md) 记录文本导入、两条关系路径及刷新字段的重存结果。
    [透视表区域、字段与汇总](../../research/xlsx/pivot-table.md) 记录筛选区位置、轴项目和多值字段的写法。
    [透视表高级筛选](../../research/xlsx/pivot-filters.md) 记录高级筛选规则、内层自动筛选重写及整日筛选扩展。
    [透视表格式](../../research/xlsx/pivot-formats.md) 对照三类格式的作用区域、字段引用与索引。
    [透视表定义扩展](../../research/xlsx/pivot-layout.md) 记录值行、替代文字与布局默认值的重存结果。
16. [comments.md](../../research/xlsx/comments.md)：`xl/comments*.xml`（`<authors>`、`<commentList>` 与富文本 `<text>`）；
17. [worksheet/protection-and-header-footer.md](../../research/xlsx/worksheet/protection-and-header-footer.md)：`<bookViews>`、`<calcPr>`、`<sheetProtection>` 与 `<headerFooter>`；
    [工作簿视图的标识](../../research/xlsx/workbook-view-uid.md) 记录同一工作簿新建窗口前后的 GUID 与视图索引。
18. [worksheet/extra-blocks.md](../../research/xlsx/worksheet/extra-blocks.md)：`<protectedRanges>`、顶层 `<sortState>`、`<phoneticPr>`、`<printOptions>`、`<rowBreaks>`/`<colBreaks>`、`<ignoredErrors>` 及 `<drawing>`/`<legacyDrawing>`/`<legacyDrawingHF>`/`<picture>`；
    [worksheet/cell-watches.md](../../research/xlsx/worksheet/cell-watches.md) 记录监视窗口的单格引用与重存结果。
    [worksheet/scenarios.md](../../research/xlsx/worksheet/scenarios.md) 记录模拟分析方案的输入文本、数字格式和保护标志。
    [表单控件属性](../../research/xlsx/form-control-properties.md) 对照扩展多选和内联列表的写出与重存结果。
    [工作表控件](../../research/xlsx/worksheet/controls.md) 对照锚点命名空间、两层兼容性分支和属性文件。
    [worksheet/x14-sparklines.md](../../research/xlsx/worksheet/x14-sparklines.md) 记录迷你图目标属性和组顺序在重存前后的变化。
    [worksheet/data-consolidate.md](../../research/xlsx/worksheet/data-consolidate.md) 记录合并计算的两种来源和首列标签的重存差异。
19. [metadata.md](../../research/xlsx/metadata.md)：`xl/metadata.xml`（`XLDAPR` 动态数组元数据、`metadataTypes`、`metadataStrings`、`futureMetadata`、`cellMetadata` 与 `valueMetadata`）；
20. [calc-chain.md](../../research/xlsx/calc-chain.md)：`xl/calcChain.xml`（`<calcChain>` 与 `<c>` 标志位）；
21. [doc-props.md](../../research/xlsx/doc-props.md)：`docProps/app.xml`（`ExtendedPropertiesPart`）与 `docProps/custom.xml`（`CustomPropertiesPart` / `vt:*`）；
22. [external-links.md](../../research/xlsx/external-links.md)：`xl/externalLinks/externalLink*.xml`（`<externalBook>`、`<ddeLink>`、`<oleLink>` 及 Excel 365 `xxl21:alternateUrls`）；
23. [chartsheet.md](../../research/xlsx/chartsheet.md)：`xl/chartsheets/sheet*.xml`（`ChartsheetPart`、`<sheetViews>`、`<sheetProtection>`、`<pageSetup>` 与 `<drawing>`）；
24. [threaded-comments.md](../../research/xlsx/threaded-comments.md)：`[MS-XLSX]` `xl/threadedComments/threadedComment*.xml` 与 `xl/persons/person.xml`（含真 Excel `tc={GUID}` 配对与 `PeoplePicker` 提及人员机制）；
25. [drawing.md](../../research/xlsx/drawing.md)、[文本框布局声明](../../research/drawingml/main/text-body-layout.md)与[线端装饰](../../research/drawingml/main/line-ends.md)：`xl/drawings/drawing*.xml`（`xdr:wsDr` 锚点、形状、图片、图表框架与 `a:` 视觉属性）；
    [drawing-alternatives.md](../../research/xlsx/drawing-alternatives.md) 记录锚点和绘图对象位置的 `mc:AlternateContent` 分支与 ChartEx 引用。
26. DrawingML [主题](../../research/drawingml/theme.md)、[主题家族与变体](../../research/drawingml/theme-family.md)（`xl/theme/theme*.xml`）及[图表](../../research/drawingml/chart.md)（`xl/charts/chart*.xml`）。
    [数值轴显示单位标签](../../research/drawingml/chart-display-units.md)、[透视图格式](../../research/drawingml/pivot-chart-formats.md)、[曲面图色带格式](../../research/drawingml/chart-surface-bands.md)、[图表底面、墙面与图片选项](../../research/drawingml/chart-surfaces.md)与[垂直线、高低点连线与涨跌柱](../../research/drawingml/chart-up-down-bars.md)记录单位标签、透视格式索引、曲面色带、三维表面图片选项与辅助线/涨跌柱的写出差异。
    [图表样式分支](../../research/drawingml/chart-styles.md)、[错误值显示](../../research/drawingml/chart-data-display.md)、[系列与标签标识](../../research/drawingml/chart-identifiers.md)和[标签引导线](../../research/drawingml/chart-label-leaders.md)分别记录图表和标签扩展。
27. [tile.md](../../research/drawingml/main/tile.md) 记录形状、图片与图表背景的平铺属性。
28. [形状几何与调整值](../../research/drawingml/main/custom-geometry.md) 记录预设形状的调整值与自定义路径在 Excel 重存前后的差异。
29. [图表配色](../../research/drawingml/chart-color-style.md) 记录关系地址、颜色和变体的顺序。
30. [图表样式](../../research/drawingml/chart-style.md) 记录样式引用、标记布局与原生样张。
31. [对象锁定与连接线端点](../../research/drawingml/main/object-locks.md) 对照对象锁定与工作表保护标志，记录端点的重存结果。
32. [绘图样式引用](../../research/drawingml/main/shape-style.md) 记录形状、图片和连接线的四项引用及颜色声明。
33. [渐变方向与区域](../../research/drawingml/main/gradient-shading.md) 记录线性和路径渐变的角度、相对矩形与重存结果。
34. [绘图效果列表与外阴影](../../research/drawingml/main/outer-shadow.md) 记录形状外阴影的位置、颜色、缩放与省略属性。
35. [发光与柔化边缘](../../research/drawingml/main/glow-soft-edge.md) 对照形状的两种半径和发光颜色。
36. [三维场景](../../research/drawingml/main/scene3d.md) 记录相机视野、缩放、光照旋转与背景平面。
37. [三维形状](../../research/drawingml/main/shape3d.md) 对照斜面、拉伸与轮廓属性的写出和省略。
38. [段落默认字符格式与字距](../../research/drawingml/main/paragraph-defaults.md) 对照形状文本、图表区、图例和标题的声明。
39. [绘图文本的列表样式](../../research/drawingml/main/list-styles.md) 对照形状、图表标题、图例和图表区的重存结果。
40. [虚线与线条连接方式](../../research/drawingml/main/line-dashes.md) 记录连接线的预设虚线与线帽，以及主题中的斜接限制。
41. [工作簿连接与文本导入](../../research/xlsx/connections.md) 记录分隔符、定宽字段和编码的重存差异。

## 6. 增量扩展约定

新增工作簿/工作表特性（如数据透视表、新 `[MS-XLSX]` `<extLst>` 强类型扩展或 Style Facade）时，遵循以下单向扩展路径：

1. **双源验证**。按 [verify-ooxml-rule](../../../.agents/skills/verify-ooxml-rule/SKILL.md) 核对规范与真实 Excel 实测证据，复用已覆盖当前场景的结论，针对变化或证据缺口补测。客观事实记录在 `docs/research/xlsx/`。
2. **公开契约**。Part Model 的类型和字段贴近 OOXML 原名，Facade 类型使用 `F*` 前缀。公开命名与设计决策的审阅时机遵循仓库的[推进与完成标准](../../../AGENTS.md#推进与完成标准)。
3. **实现与回归**。在 `src/parts/` 通过 `XmlReader` 流式读取单个 Part 的声明，在 `src/facade/` 按需处理引用和跨 Part 语义。补齐单元测试、使用脱敏 Excel 样张的集成测试及中英双语 README。
