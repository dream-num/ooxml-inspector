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
   - 为建立稀疏索引，工作表解析器按顺序推算省略的 `row/@r` 和 `c/@r`（该输入在 Excel 中[未实测](../../research/xlsx/worksheet/cells.md#未实测范围)，原始属性可经 `WorksheetPart.xmlDocument()` 核对）。
   - 纯列表容器省略时返回 `[]`；声明的 `count` 与实际数组长度分开保留，不互相校验或覆盖。显式空容器是否合法以具体元素规则为准（例如 `pivotCaches` 出现时至少含一项）。
3. **纯数据节点与 `<extLst>` 判别联合**：常规子元素不持有 `XmlNode`；已建模扩展按 URI（忽略大小写匹配、保留原文）返回强类型分支，未建模扩展通过 `XmlReader.readNode()` 无损保留为 `UnknownExtension`（`{ type: 'unknown', uri, node }`，允许真实 Excel 写出的零子元素自闭合 `<ext uri="..."/>`）。
4. **Part 级按需 XML Tree**：每个 Part 级对象实现 `XmlPartModel`（`path`、`rawPart`、`xmlDocument()`），首次调用 `xmlDocument()` 懒解析并缓存，失败不缓存。
5. **命名贴近 OOXML**：Part Model 字段沿用规范原名，完整字段与枚举定义以 `dist/*.d.ts` 为单一事实源。

### Facade 通用约定

所有高层语义查询运行在 Part Model 内存对象之上，采用 `F*` 前缀命名；Part 级下钻统一经 `.parts`，元素级下钻统一经 `.partModel`，详细契约见 [facade/README.md](./facade/README.md)。纯函数辅助：`richTextToPlainText`、`drawingTextBodyToPlainText`、`resolveCellValue`。

## 2. 目录布局

```text
packages/xlsx/src/
├── index.ts                      # 最小 @public 导出面
├── errors.ts                     # XlsxError 与错误码
├── common/                       # namespace / cell-ref / text / xml-attr / part-base
├── parts/                        # Part Model（专题设计见 docs/design/xlsx/parts/）
│   ├── shared/                   # RichText、UnknownExtension & readExtLst、drawing-marker、pivot-area、修订标识
│   ├── workbook/                 # xl/workbook.xml
│   ├── shared-strings/           # xl/sharedStrings.xml
│   ├── styles/                   # xl/styles.xml
│   ├── worksheet/                # xl/worksheets/sheet*.xml
│   ├── chartsheet/               # xl/chartsheets/sheet*.xml
│   ├── table/                    # xl/tables/table*.xml
│   ├── query-table/              # xl/queryTables/queryTable*.xml
│   ├── connections/              # xl/connections.xml
│   ├── pivot-table/              # xl/pivotTables/pivotTable*.xml
│   ├── pivot-cache-definition/   # xl/pivotCache/pivotCacheDefinition*.xml
│   ├── pivot-cache-records/      # xl/pivotCache/pivotCacheRecords*.xml
│   ├── slicers/                  # xl/slicers/slicer*.xml
│   ├── slicer-cache/             # xl/slicerCaches/slicerCache*.xml
│   ├── comments/                 # xl/comments*.xml
│   ├── threaded-comments/        # xl/threadedComments/threadedComment*.xml
│   ├── persons/                  # xl/persons/person.xml
│   ├── metadata/                 # xl/metadata.xml
│   ├── calc-chain/               # xl/calcChain.xml
│   ├── doc-props/                # docProps/app.xml & docProps/custom.xml
│   ├── external-links/           # xl/externalLinks/externalLink*.xml
│   ├── form-control-properties/  # xl/ctrlProps/ctrlProp*.xml
│   └── drawing/                  # xl/drawings/drawing*.xml（xdr: 宿主，复用 drawingml）
└── facade/                       # Facade（专题设计见 docs/design/xlsx/facade/）
    ├── shared/                   # lazy-rel-part.ts、name-match.ts
    ├── workbook/                 # FWorkbook 与关系加载器
    ├── worksheet/                # FWorksheet、FCell、FRange、FRow、FCol、FFormula、验证、条件格式、实体与索引
    ├── style.ts / font.ts / fill.ts / border.ts / color.ts / number-format.ts
    ├── drawing.ts                # FDrawingAnchor、FDrawingObject 与六类绘图对象门面
    └── chartsheet.ts             # FChartsheet 与 ChartsheetParts
```

## 3. Part Model 按需加载与专题路由

| OOXML Part | 顶层类型 | 访问入口 | 加载时机与缓存 | 专题设计 |
| --- | --- | --- | --- | --- |
| `xl/workbook.xml` | `WorkbookPart` | `wb.parts.workbook` | `openWorkbook()` 时流式解析 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/sharedStrings.xml` | `SharedStringsPart` | `wb.parts.sharedStrings()` | 首次调用或 `t="s"` 格读值；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/styles.xml` | `StylesPart` | `wb.parts.styles()` | 首次样式查询；`FWorkbook` 缓存 | [parts/styles.md](./parts/styles.md) |
| `xl/worksheets/sheet*.xml` | `WorksheetPart` | `ws.parts.worksheet` | 首次访问该表；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/chartsheets/sheet*.xml` | `ChartsheetPart` | `cs.parts.chartsheet` | 首次访问该表；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/tables/table*.xml` | `TablePart` | `ws.parts.tables()` | 首次表格查询；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/queryTables/queryTable*.xml` | `QueryTablePart` | `ws.parts.queryTables()` | 首次调用（工作表+表格两条路径）；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/connections.xml` | `ConnectionsPart` | `wb.parts.connections()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/pivotTables/pivotTable*.xml` | `PivotTablePart` | `ws.parts.pivotTables()` | 首次调用按关系顺序解析；按路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/pivotCache/pivotCacheDefinition*.xml` | `PivotCacheDefinitionPart` | `wb.parts.pivotCacheDefinition(id)` / `pivotCacheDefinitions()` | 按需解析；同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/pivotCache/pivotCacheRecords*.xml` | `PivotCacheRecordsPart` | `wb.parts.pivotCacheRecords(id)` | 沿定义 `.rels` 按需解析；同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/slicers/slicer*.xml` | `SlicersPart` | `ws.parts.slicers()` | 沿 `slicerList` 按需解析；按路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/slicerCaches/slicerCache*.xml` | `SlicerCacheDefinitionPart` | `wb.parts.slicerCaches()` | 沿工作簿扩展按需解析；同路径复用 | [parts/pivot-and-slicers.md](./parts/pivot-and-slicers.md) |
| `xl/comments*.xml` | `CommentsPart` | `ws.parts.comments()` | 首次批注查询；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/threadedComments/threadedComment*.xml` | `ThreadedCommentsPart` | `ws.parts.threadedComments()` | 首次线程批注查询；按路径复用 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/persons/person.xml` | `PersonsPart` | `wb.parts.persons()` | 首次人员或线程批注查询；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/metadata.xml` | `MetadataPart` | `wb.parts.metadata()` | 首次调用或 `FCell.formula()` 查 `cm > 0`；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/calcChain.xml` | `CalcChainPart` | `wb.parts.calcChain()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/externalLinks/externalLink*.xml` | `ExternalLinkPart` | `wb.parts.externalLinks()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `xl/ctrlProps/ctrlProp*.xml` | `FormControlPropertiesPart` | `ws.parts.formControlProperties(rId?)` | 按需沿控件关系加载；按路径复用 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md) |
| `xl/drawings/drawing*.xml` | `DrawingPart` | `ws.parts.drawing()` / `cs.parts.drawing()` | 首次绘图查询；按路径缓存 | [parts/drawing-and-controls.md](./parts/drawing-and-controls.md) |
| `xl/theme/theme*.xml` | `ThemePart` | `wb.parts.theme()` | 首次主题或主题色查询；`FWorkbook` 缓存 | [../drawingml/main.md](../drawingml/main.md) |
| `xl/charts/chart*.xml` | `ChartPart` | `ws.parts.charts()` / `cs.parts.charts()` | 首次调用；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/charts/chartEx*.xml` | `ChartExPart` | `ws.parts.chartExs()` / `cs.parts.chartExs()` | 首次调用；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/charts/style*.xml` | `ChartStylePart` | `wb.parts.chartStyle(chart)` | 首次请求该图表样式；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `xl/charts/colors*.xml` | `ChartColorStylePart` | `wb.parts.chartColorStyle(chart)` | 首次请求该图表配色；按路径缓存 | [../drawingml/charts.md](../drawingml/charts.md) |
| `docProps/core.xml` | `CoreProperties` | `wb.parts.coreProperties()` | 首次调用；`Package` 缓存 | [../opc.md](../opc.md) |
| `docProps/app.xml` | `ExtendedPropertiesPart` | `wb.parts.extendedProperties()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |
| `docProps/custom.xml` | `CustomPropertiesPart` | `wb.parts.customProperties()` | 首次调用；`FWorkbook` 缓存 | [parts/workbook-and-worksheet.md](./parts/workbook-and-worksheet.md) |

## 4. Facade 专题索引

- [facade/README.md](./facade/README.md)：`FWorkbook`、`FWorksheet`、`FChartsheet`、`FRange`、`FCell`、`FRow`、`FCol`、实体门面、数据验证与条件格式门面。
- [facade/styles.md](./facade/styles.md)：`FDeclaredStyle`、`FStyle`、`FNamedStyle`、`FDifferentialStyle`、数字格式与主题色推导。
- [facade/formulas.md](./facade/formulas.md)：`FFormula` 与共享公式/数组/模拟运算表展开。
- [facade/drawing.md](./facade/drawing.md)：`FDrawingObject`、`FDrawingAnchor`、MCE 支持清单与按需关系解引用。

## 5. 错误边界（`XlsxError` 与下层错误透出）

- 底层 ZIP/OPC 错误（`OpcError`）、XML 语法/UTF-8 错误（`XmlError`）以及 `wb.parts.theme()`（`INVALID_THEME`）与 `parts.charts()`、`parts.chartExs()`、`wb.parts.chartStyle(chart)`、`wb.parts.chartColorStyle(chart)`（`INVALID_CHART`）触发的 `DrawingMlError` 原样透出（`DrawingMlError` 由本包重导出）。
- `ws.parts.drawing()` / `cs.parts.drawing()` 内部遇到 `DrawingMlError` 时，统一包装为 `XlsxError('INVALID_DRAWING', ..., { path, cause })`。
- SpreadsheetML 领域结构与 Facade 参数错误抛出 `XlsxError`：

| `XlsxError.code` | 触发条件 |
| --- | --- |
| `MISSING_WORKBOOK` | 包根关系中找不到 `officeDocument` 目标 Part |
| `INVALID_WORKBOOK` | `workbook.xml` 根/属性/枚举、`fileSharing`、自定义视图、`xr2:uid`、`pivotCaches`、切片器缓存引用、计算特性/属性/兼容版本扩展非法，或向 `definedName*()` 传入跨工作簿 `FSheet` |
| `MISSING_SHEET_PART` | `<sheet r:id="...">` 指向的 worksheet Part 不存在 |
| `INVALID_SHARED_STRINGS` | `sharedStrings` 关系目标缺失，或根节点不是 `<sst>` |
| `INVALID_SHARED_STRING_INDEX` | Facade 解引用 `t="s"` 时索引非法、缺少 `sharedStrings.xml` 或索引越界 |
| `INVALID_WORKSHEET` | 工作表根/区块/属性、控件/锚点/控件 MCE、自定义视图、`sheetCalcPr`、`cellWatches`、合并计算、方案、切片器引用、`x14` 扩展、`xr:uid` 或 `<hyperlink r:id>` 关系非法 |
| `INVALID_CELL_REF` | 任意工作表坐标/区域声明（含自定义视图、透视高级筛选内层、方案、`x14` 扩展、迷你图、`cellWatch`）或 Facade 坐标/范围参数非法或起止倒置 |
| `INVALID_CELL_VALUE` | 单元格数值、布尔值、类型枚举或公式属性非法 |
| `INVALID_FORMULA` | [共享公式展开](./facade/formulas.md#32-共享公式shared与-si-偏移展开)时遇到缺 `si`、孤儿/重复 `si`、越界、顺序非法，或展开语法触发 `FormulaError`（保留于 `cause`） |
| `INVALID_STYLES` | `styles.xml` 缺失/畸形/记录非法，或[样式门面查询](./facade/styles.md#12-查询边界与错误时机)出现损坏引用或歧义 |
| `INVALID_TABLE` | `<tablePart r:id>` 目标缺失、`table*.xml` 结构/顺序/修订标识（`xr:uid`/`xr3:uid`）或属性非法 |
| `INVALID_QUERY_TABLE` | 查询表关系/目标、单表多关联、字段唯一性、`xr16:uid` 或开关组合非法 |
| `INVALID_PIVOT_TABLE` | 透视表关系/目标、顶层顺序/基数、`location`、字段、轴项目、高级筛选、格式区域或定义扩展非法 |
| `INVALID_COMMENTS` | `comments` 关系重复/缺失、`comments*.xml` 结构非法，或 [Facade 查询批注](./facade/README.md#22-工作表区域与单元格srcfacadeworksheet)时作者索引越界 |
| `INVALID_METADATA` | `sheetMetadata` 关系重复/缺失、`metadata.xml` 结构/扩展非法，或 `FCell.formula()` 解引用数组 `cm` 越界 |
| `INVALID_CONNECTIONS` | `connections` 关系重复/外部/缺失、空集合、ID 或名称重复、属性/子元素非法 |
| `INVALID_CALC_CHAIN` | `calcChain` 关系重复/缺失、`calcChain.xml` 为空/乱序/属性非法 |
| `INVALID_EXTENDED_PROPERTIES` | `extended-properties` 关系重复/缺失、`docProps/app.xml` 结构或变体值非法 |
| `INVALID_CUSTOM_PROPERTIES` | `custom-properties` 关系重复/缺失、`docProps/custom.xml` 缺失必填项、`pid < 2`、重复 `(fmtid, pid)` 或变体值非法 |
| `INVALID_EXTERNAL_LINK` | `<externalReference r:id>` 目标缺失或类型不符、`externalLink*.xml` 结构冲突/乱序/属性非法 |
| `INVALID_PIVOT_CACHE_DEFINITION` | 缓存定义关系/目标非法，或区块顺序、必填项、字段分组、计算项或已知扩展非法 |
| `INVALID_PIVOT_CACHE_RECORDS` | 缓存记录关系/目标非法，或记录结构、必填项、属性值非法 |
| `INVALID_CHARTSHEET` | `chartsheet` 目标缺失、根节点/必填区块/自定义视图/Strict 限制或属性非法 |
| `INVALID_THREADED_COMMENTS` | `threadedComment` 关系重复/缺失、结构乱序、GUID/时间/布尔非法或 mention 越界 |
| `INVALID_PERSONS` | `person` 关系重复/缺失、缺失 `displayName`/`id`、重复 `id` 或 GUID 非法 |
| `INVALID_FORM_CONTROL_PROPERTIES` | 控件关系无效、`ctrlProp` 目标缺失或属性文件结构/属性非法 |
| `INVALID_SLICERS` | 工作表视图关系/目标无效、视图集合或属性非法 |
| `INVALID_SLICER_CACHE` | 工作簿切片器缓存关系/目标无效或缓存声明非法 |
| `INVALID_DRAWING` | `<drawing r:id>` 关系/目标无效、`drawing*.xml` 锚点/对象/内嵌 DrawingML 校验失败，或[绘图门面解引用](./facade/drawing.md#4-关系解引用与错误边界)图片/内容部件关系无效 |

## 6. 增量扩展约定

新增 Part Model、`[MS-XLSX]` `<extLst>` 强类型扩展或 Facade 视图时，遵循以下路径：

1. **双源验证**：按 [verify-ooxml-rule](../../../.agents/skills/verify-ooxml-rule/SKILL.md) 核对规范与真机 Excel 实测证据，客观事实记录在 `docs/research/xlsx/`。
2. **公开契约**：Part Model 字段贴近 OOXML 原名，Facade 类型采用 `F*` 前缀；命名与契约审阅时机遵循[推进与完成标准](../../../AGENTS.md#推进与完成标准)。
3. **实现与文档落位**：单 Part 流式解析写入 `src/parts/`，刻意偏离与局部不变量写入对应 `docs/design/xlsx/parts/*.md`；跨 Part 语义写入 `src/facade/` 与 `docs/design/xlsx/facade/*.md`；包双语 README 按 [AGENTS.md](../../../AGENTS.md#推进与完成标准) 边界决定是否同步更新。
