# 工作簿与工作表 Part Model 专题设计

本文档记录 `WorkbookPart`、`WorksheetPart`、`ChartsheetPart`、`TablePart`、`MetadataPart`、`ConnectionsPart`、`QueryTablePart` 及工作簿/工作表 `extLst` 扩展中**超出通用约定**的刻意偏离、局部硬不变量与研究依据。通用省略、容器与扩展通则见 [../README.md](../README.md#1-三层检查视图与统一通则)，逐字段定义见 `dist/*.d.ts`。

## 1. 工作簿扩展、文件共享与视图

- **计算特性与工作簿属性扩展（`WorkbookPart.extLst`）**：
  - `calcFeatures` 忽略大小写匹配 URI 并保留拼写与 `feature.name` 原文（允许重复）；因规范正文与实测拼写有差异，不按枚举过滤，也不据此推断实际使用了哪些函数（[计算特性实测](../../../research/xlsx/calculation-features.md)）。
  - 同名 `workbookPr` 扩展拆为 `x14WorkbookPr` 与 `x15WorkbookPr`（与标准 `WorkbookPart.workbookPr` 分开），空元素保留对象。`x14WorkbookPr.defaultImageDpi` 按 XSD `unsignedInt` 读取——[Excel 重存样张](../../../research/xlsx/workbook-properties.md)出现过正文未列出的 `330` 和 `32767`，不可按正文枚举拒收；`accuracyVersion` 同理按无符号整数读取。`workbookCompatibilityVersion` 同时存在两版本号时，要求 `setVersion >= warnBelowVersion`。
- **文件声明（[规范分歧与样张](../../../research/xlsx/workbook-declarations.md)）**：`conformance` 不从命名空间推断。按第 2 级读取 `functionGroups`，保留内建组数与显式分组，允许名称省略，不按 Office 的 32 字符和 255 组限制拒收。`oleSize.ref` 按单格或矩形区域检查并保留原文。`fileRecoveryPr` 按顺序保留每条声明，正文和 XSD 默认值冲突的 `autoRecover`、`dataExtractLoad` 省略时均为 `undefined`。
- **文件共享设置（`WorkbookPart.fileSharing`）**：空元素保留全字段 `undefined` 的对象；旧式 `reservationPassword` 仅限 Transitional 且保留十六进制大小写；`hashValue`/`saltValue` 去除 XML 空白后走 Base64 校验；不要求属性成组出现，不验证密码（[文件共享实测](../../../research/xlsx/file-sharing.md)）。
- **工作簿窗口视图**：依据 [Excel 重存实测](../../../research/xlsx/workbook.md#工作簿视图-tabratio-边界输入读取与重存)，按第 3 级放行 `workbookView/@tabRatio` 的无符号小数写法（小数点两侧均为一位或多位数字）。`WorkbookView.tabRatio` 返回 `undefined`，不取整或补默认值，工作簿 Part 记录 `INVALID_VALUE`（`element: 'workbookView'`、`attribute: 'tabRatio'`、`rawValue` 为原文）。合法无符号整数无诊断。放宽仅限该小数写法，其他非法值及自定义视图的校验保持不变。
- **空页签关系标识**。显式 `sheet/@r:id=""` 无法指向有效关系，但 [Excel 无提示打开，重存后原表内容丢失](../../../research/xlsx/workbook.md#空页签关系标识)。按第 3 级保留 `WorkbookSheetRef.rId` 的空字符串，每处在 `WorkbookPart` 记录 `INVALID_VALUE`（`sheet`、`id`、`rawValue: ''`）。缺少属性时 Part Model 仍报 `INVALID_WORKBOOK`，非空标识找不到关系时 Facade 仍报 `MISSING_SHEET_PART`。
- **页签索引与可见性**。按[第 3 级](../../architecture.md#part-model-校验宽严分级)放行 [Excel 无提示读取的两种写法](../../../research/xlsx/workbook.md#非标准活动页签与可见性) `workbookView/@activeTab="-1"` 和 `sheet/@state="show"`。对应字段为 `undefined`，每处原文记入 `WorkbookPart` 的 `INVALID_VALUE` 诊断。Facade 沿用省略时的索引 0 和可见状态。
- **工作簿与页签自定义视图**：同一集合内 GUID 必须唯一，跨 Part 的 GUID 对应与 `activeSheetId` 留给 Facade。`WorkbookPart.customWorkbookViews`（保留窗口宽高省略态）与 `WorksheetPart.customSheetViews` 省略容器返回 `[]`，显式容器至少含一项；`ChartsheetPart.customSheetViews` 省略返回 `undefined`，允许显式空容器返回 `[]`。两类页签的 `customSheetView.scale` 按 XSD `unsignedInt` 读取（保留显式 `0`）——[Excel 重存结果](../../../research/xlsx/custom-views.md#边界输入读取与重存)包含 `9` 和 `401`，不按正文 10–400 范围拒收。
- **工作表透视选区**。见[规范差异与公开文件](../../../research/xlsx/worksheet/views-and-page.md#透视选区)。`SheetView.pivotSelections` 和普通 `selections` 各保留最多四项。每个 `PivotSelection` 复用 `PivotArea`，仅有替代分支时区域为 `undefined`，可查工作表 XML。缺少区域且无替代分支等结构错误报 `INVALID_WORKSHEET`。
  - 按两版 XSD 保留可选 `rId`、窗格原值、轴和无符号索引，不套用 Office 的窗格解释与更窄数值范围。`min`、`start`、`max`、`label`/`data` 及 `<pivotArea>` 中窄于 XSD 的 MS-OI29500 约束在缺少桌面实测前按第 2 级取 XSD 宽口径读取。不查目标透视表，也不推算地址。

### 单元格与值元数据

`wb.parts.metadata()` 和查询带 `cm` 的数组公式共用一次元数据加载。已知扩展的负载错误、MDX 必填项缺失或子元素违反四选一约束，均在读取该 Part 时抛出 `INVALID_METADATA`。

- `MetadataPart.mdxMetadata` 按记录顺序保留函数代码 `f` 和实际子元素 `value.type`，不从一方推导另一方。声明计数与数组长度独立。按 XSD 保留索引、格式号和区域标记，未按 Office 的数值上限、区域列表或 `ct` 与 `si`、`fi` 的组合限制拒收。
- [扩展位置与样张](../../../research/xlsx/metadata.md#富值和动态数组扩展)显示，规范与原生样张使用不同层级。`FutureMetadata.extLst` 和 `FutureMetadataBlock.extLst` 两层均按 URI 识别动态数组和富值块，不合并或挪动条目。动态数组属性中的扩展也单独保留。按 XSD 读取 `fCollapsed`，不强制为假。未知扩展仍保留 XML。`rvb.i`、`rc.v` 和 MDX 字符串索引均不解引用。

### 易失依赖

`wb.parts.volatileDependencies()` 沿工作簿的单条内部关系按需读取 `VolatileDependenciesPart`。无关系时缓存 `undefined`。关系重复、指向外部、目标缺失或声明结构非法时抛出 `INVALID_VOLATILE_DEPENDENCIES`，失败可重试。

- 依据[规范与 Excel 实测](../../../research/xlsx/volatile-dependencies.md)，按原序保留依赖类型、主参数、主题及引用。标准子元素须与根元素使用同一版 SpreadsheetML 命名空间。`first`、`v` 和每个 `stp` 按 `ST_Xstring` 解码，空 `<stp/>` 在 `subtopics` 中占一项。省略的 `t` 保留为 `undefined`，不按类型转换缓存文本。
- `tr/@r` 缺失时按结构错误处理，显式声明的非法单格引用抛出 `INVALID_CELL_REF`，合法时保留原文。`s` 按无符号整数读取。不核对工作表或单元格是否存在，不访问 RTD 或 OLAP 服务。

### 外部工作簿的替代 URL

`ExternalLinkPart` 按[扩展规范与原生样张](../../../research/xlsx/external-links.md)将主引用 `ExternalBook.rId` 与 `ExternalBook.alternateUrls` 分开保留。仅识别 `externalBook` 直属的 `xxl21:alternateUrls`，至多一次。原生样张将它写在 `sheetNames` 前，读取时独立校验三个标准子元素的顺序。其他未建模的命名空间扩展仍可通过 `xmlDocument()` 检查。

- 省略容器时返回 `undefined`，显式空容器返回四个字段均为 `undefined` 的对象。`driveId`、`itemId` 保留 XML 字符串原文。按序读取可选的 `absoluteUrl` 和 `relativeUrl`，各至多一次。
- 两种 URL 仅保留 `rId`。主引用按主命名空间区分 Strict 与 Transitional，替代引用按扩展 XSD 固定读取 Transitional 关系属性。必填标识去掉首尾 XML 空白后须非空，返回原文。重复、乱序、未知的 `xxl21` 子元素或 URL 元素内容非法均抛出 `INVALID_EXTERNAL_LINK`。
- 不从关系表推断缺失声明，不选择或访问外部路径。调用方可通过 `rawPart.relationship(rId)` 核对关系目标。

## 2. 修订标识（`xr* : uid`）

- `WorkbookView.uid` 读取 `xr2:uid`（视图间不校验齐全或互异，[工作簿视图实测](../../../research/xlsx/workbook-view-uid.md)）；`WorksheetPart`、`TablePart`、`AutoFilter`、`CellStyle`、`Hyperlink`、`DataValidation`、`X14DataValidation`、`SheetComment` 读取 `xr:uid`；`TableColumn.uid` 读取 `xr3:uid`；`Connection.uid` 与 `QueryTablePart.uid` 读取 `xr16:uid`。
- [传统批注](../../../research/xlsx/comments.md)的 `SheetComment.uid` 与 `guid`、`shapeId` 分开保留，不按修订标识判重，也不与线程批注 ID 匹配。
- 所有声明的 `uid` 均在首尾仅去 XML 空白后按 `ST_Guid` 校验。[复制工作表](../../../research/xlsx/revision-uids.md)或[删除其他超链接](../../../research/xlsx/worksheet/hyperlinks-dv-tables.md#超链接的标识与关系编号)后，各对象标识可能独立变化，因此不跨对象补值或要求相等。

## 3. 工作表数据与高级区块

- **工作表与行的 `x14ac:dyDescent`**。按 `x14ac` 扩展命名空间分别读取 `SheetFormatPr.dyDescent`（[工作表实测](../../../research/xlsx/worksheet/sheet-format-pr.md#x14acdydescent-扩展属性)）和 `Row.dyDescent`（[行实测](../../../research/xlsx/worksheet/rows.md#x14acdydescent-扩展属性)）。两处省略时均为 `undefined`，行不继承工作表的值。按 XSD 的 `xsd:double` 保留零和负数（与 `defaultRowHeight`、`ht` 的非负限制不同），不记诊断。沿用工作表的有限 `double` 校验，非法或非有限值抛出 `INVALID_WORKSHEET`。仅保留 `defaultRowHeight`、`ht` 和 `customHeight` 的原始声明，不推导 MS-XLSX §2.5.3 所述的 `customHeight` 变化。
- **工作表自定义属性**。按[声明与关系规则](../../../research/xlsx/worksheet/custom-properties.md)，`WorksheetPart.customProperties` 保留每项解码后的 `name` 和未经裁剪的 `rId`。ECMA-376 和两版 XSD 允许重名，Office 条注另要求名称忽略大小写后唯一。每项以自身的关系 ID 定位载荷，重名不会引起歧义，因此保留全部声明，不推断语言区域或折叠大小写。缺少必填属性、非空条目和容器结构错误在加载工作表时抛出 `INVALID_WORKSHEET`。非常规位置的替代分支留给工作表的 `xmlDocument()`，不选择分支或仅凭分支内的内容判定容器为空。
  - 目标载荷本身无固定格式，不另设 `.parts` 入口；读取原始载荷或未列出关系时，直接通过 `ws.rawPart.resolveRel(prop.rId)` 与 `ws.rawPart.relationships()` 检查。
- **首页码**。依据[负首页码往返](../../../research/xlsx/worksheet/views-and-page.md#负首页码)，仅在工作表直接子元素 `pageSetup` 按第 3 级放行 `firstPageNumber="-1"`。字段为 `undefined`，原文记入 `WorksheetPart` 的 `INVALID_VALUE` 诊断，独立保留 `useFirstPageNumber`。自定义视图继续校验无符号整数。
- **线程批注与人员目录的 GUID**。依据 [Excel Online 原生写出与 Mac 单变量重存](../../../research/xlsx/threaded-comments.md#guid-的声明与词法)，在这两个 Part 内沿用[第 1 级](../../architecture.md#part-model-校验宽严分级)策略。规范正文与 XSD 均要求大写，故无第 2 级的规范分歧。小写有 Excel 原生写出依据，按原始大小写保留，不记第 3 级诊断。Mac 重存转为大写，不能据此改写输入。
  - `threadedComment` 的 `id`、`personId`、`parentId` 和 `person` 的 `id` 接受大小写混排。同一扩展的 `mentionpersonId` 和 `mentionId` 依据 Mac 重存结果采用相同词法。仅去除首尾 XML 空白，仍要求花括号、8-4-4-4-12 分组与十六进制字符。
  - 各 Part 内的批注和人员分别按忽略大小写的 `id` 判重，与 Facade 的作者、提及和父批注查找一致。重复或格式错误仍按所属 Part 抛出 `INVALID_THREADED_COMMENTS` 或 `INVALID_PERSONS`。其他 Part 的 GUID 规则不变。
- **传统批注属性**。`SheetComment.commentPr` 保留正文 `<text>` 后至多一次的 `<commentPr>`，省略时为 `undefined`。按[第 2 级](../../architecture.md#part-model-校验宽严分级)策略与[批注属性规范分歧](../../../research/xlsx/comments.md#批注属性与锚点)，`CommentPr` 同时读取 `sml.xsd` 声明的 12 个属性及 §18.7.5 正文额外列出的 `uiObject`、`rowHidden`、`colHidden`，其中 `altText` 按 `ST_Xstring` 解码并保留空串；`CommentAnchor` 同 `WorksheetObjectAnchor` 读取 `moveWithCells`、`sizeWithCells` 及 §18.3.1.1 正文的 `z-order`（`zOrder`）。所有可选属性均不补默认值。
  - `<commentPr>` 与必填且唯一的 `<anchor>` 沿用批注的 SpreadsheetML 命名空间。`CommentAnchor` 按序读取 `from`、`to` 各一次。依据 [XSD 与 Excel 实测的差异](../../../research/xlsx/comments.md#批注属性的边界输入读取与重存)，与工作表控件共用端点读取规则。端点允许宿主或同版 `xdr` 命名空间，各自保留 `namespace`。内部坐标按同版 `xdr` 的 `DrawingMarker` 读取，不混用 Strict 与 Transitional。
  - 结构、命名空间或属性词法错误抛出 `INVALID_COMMENTS`。偏移量解析产生的 `DrawingMlError` 保留在该错误的 `cause` 中，XML 语法错误原样透出 `XmlError`。
- **传统批注框**。`ws.parts.legacyDrawing()` 沿工作表 `legacyDrawing` 的显式关系读取 [VML 部件](../../../research/xlsx/comments.md#传统批注框)。无引用返回 `undefined`。不从 `legacyDrawingHF` 或其他关系猜测目标。引用的关系缺失、类型不符、指向外部、目标缺失或已建模声明损坏均在调用时抛 `INVALID_VML_DRAWING`，底层 XML 语法错误透出 `XmlError`。
  - `VmlDrawingPart.shapes` 按文档顺序保留顶层形状的元素名、ID、样式原文、各个 `ClientData` 和[图片来源与链接](./drawing-and-controls.md#页眉页脚绘图)。[表单控件与批注框](./drawing-and-controls.md#vml-工作表对象)共享同一套直接声明。批注正文由 `ws.parts.comments()` 独立加载，不在两份部件间推断配对。

- **区域引用原文**。工作表范围、合并区域、超链接、表格、传统批注、自动筛选、排序状态及排序条件的 `ref` 保留 XML 属性值。各元素仍按自身规则校验引用。`SheetDimension` 与 `MergeCell` 只含 `readonly ref: string`。例如 [Excel 读取小写合并区域](../../../research/xlsx/worksheet/merge-cells.md)后会在重存时改写大小写。要核对原始拼写，应在重存前读取输入文件的 `ws.parts.worksheet.mergeCells`。
- **稀疏索引与省略坐标补算（`WorksheetPart.rows`）**：为建立稀疏索引，工作表解析器按顺序推算省略的 `row/@r` 和 `c/@r`（该输入在 Excel 中[未实测](../../../research/xlsx/worksheet/cells.md#未实测范围)，原始属性可经 `WorksheetPart.xmlDocument()` 核对）。
- **条目扩展**按所属元素保存。工作簿视图、工作表和图表工作表的单个视图、行、单元格、标准条件格式及其阈值、表列和列的 XML 映射分别保留自己的 [`extLst`](../../../research/xlsx/element-extensions.md)。每处按文档顺序返回 `readonly UnknownExtension[]`，不并入上层的扩展列表。省略或空列表沿用 `[]`，原始写法可查 `xmlDocument()`。行和单元格省略扩展时复用冻结的空列表，避免逐格分配。
- **文本空白**。依据 [XML 作用域和共享字符串实测](../../../research/xlsx/shared-strings.md)与[单元格实测](../../../research/xlsx/worksheet/cells.md)，流式解析沿共享字符串、工作表和传统批注的元素路径传递 `xml:space`。最近的 `preserve` 对应 `true`，`default` 对应 `false`。没有生效声明或对应元素时字段为 `undefined`。只有 XML 命名空间下的这两个值能覆盖祖先声明，声明位置可查 `xmlDocument()`。
  - `RichText.preserveSpace` 对应 `<si>`、`<is>` 或批注 `<text>` 下的直系 `<t>`，`RichTextRun.preserveSpace` 对应各段 `<r>/<t>`。两者的 `t` 均保留 `ST_Xstring` 解码后的全部空白，注音范围仍按原文长度校验。
  - `Cell.vPreserveSpace` 对应 `<c>/<v>`。`Cell.v` 保留 XML 解码后的原文，字符串缓存的 `ST_Xstring` 解码和空白处理见 [Facade](../facade/README.md#文本值与原始空白)。
- **单元格公式（`CellFormula.text`）**：保留解码后的正文，包括前导等号与空格。[前导等号实测](../../../research/xlsx/worksheet/formulas.md#公式正文的前导等号)中，单个前导等号符合 XSD 字符串类型，超出表达式文法，Excel 无弹窗重算。按第 2 级读取，沿用排序区域简写的诊断方式，首个非空格字符为 `=` 时每个 `<f>` 记一条 `INVALID_VALUE`（`element: 'f'`，省略 `attribute`，`rawValue` 为完整正文），不在此层解析表达式。
- **合并计算（`WorksheetPart.dataConsolidate`）**：`startLabels` 与 `leftLabels` 分开保留以对照重存差异；校验 `dataRefs.items` 的名称或工作表+区域组合与坐标，保留外部 `rId`，不解析来源（[合并计算实测](../../../research/xlsx/worksheet/data-consolidate.md)）。
- **模拟分析方案（`WorksheetPart.scenarios`）**：校验同表内解码后的方案名不完全重复，保留 `current`/`show` 零基索引、显式空 `sqref` 原文与 `inputCells`（[方案实测](../../../research/xlsx/worksheet/scenarios.md)）。
- **重算声明（`sheetCalcPr`）与监视窗口（`cellWatches`）**：`sheetCalcPr` 与 `WorkbookPart.calcPr` 分开保留 `fullCalcOnLoad`，空元素保留对象，不合并两处标志（[重算实测](../../../research/xlsx/worksheet/sheet-calc-pr.md)）。`cellWatches` 显式容器至少一项，保留单格 A1 原文与重复项，允许落在 `dimension` 外且不扩展稀疏索引（[监视窗口实测](../../../research/xlsx/worksheet/cell-watches.md)）。
- **区域引用分级**。Strict 与 Transitional XSD 都把 `ST_Ref` 定义为字符串，把 `ST_Sqref` 定义为它的列表，没有限定端点写法。下列九处的简写或绝对标记符合 XSD，但元素正文或 MS-OI29500 的约束更窄。按[第 2 级](../../architecture.md#part-model-校验宽严分级)保留完整属性原文，不记诊断。由 [Facade](../facade/README.md#区域与关联实体) 在查询时解释坐标。已实测弹窗的输入仍按第 4 级拒绝。
- **工作表范围**。§18.3.1.35 不允许整行、整列写法。[使用范围实测](../../../research/xlsx/worksheet/dimension.md)显示 Excel 接受网格内的简写，重存时按内容重算。`dimension/@ref` 接受有序且不带 `$` 的网格内简写。缺失、端点不完整及越界简写抛 `INVALID_CELL_REF`。倒序和带 `$` 的声明虽能静默打开，但重算结果无法验证 Excel 如何解释这些端点，暂不放行。
- **其他工作表区域**。依据[区域引用实测](../../../research/xlsx/worksheet/sqref-shorthand.md)，`hyperlink/@ref` 和 `dataRef/@ref` 接受整行、整列简写及显式 A1 端点的绝对标记。`mergeCell/@ref` 接受单行简写及显式 A1 端点的绝对标记。整列和跨多行合并的简写未实测，维持原边界。
- **标准区域列表**。依据同组实测和[条件格式绝对标记实测](../../../research/xlsx/worksheet/auto-filter-cf.md#条件格式区域的绝对标记)，`protectedRange`、`dataValidation`、`ignoredError`、`conditionalFormatting` 和 `scenarios` 的 `sqref` 按项解析。整行（1–1048576）、整列（A–XFD）简写可以与带绝对标记的显式 A1 引用混用。简写自身不接受 `$`，坏项使整个列表抛 `INVALID_CELL_REF`。条件格式允许省略但拒绝显式空列表，方案保留显式空列表。x14 的 `xm:sqref` 单独解析。
  - 列表以 XML 空白分隔。遇到不间断空格等其他空白时，保留各元素既有的兼容边界。条件格式只允许显式 A1 引用，保护区域、标准数据验证和忽略错误只允许无绝对标记的引用，方案拒绝此类分隔符。
- **标准数据验证的列表与公式**。依据[规范与 Excel 实测](../../../research/xlsx/worksheet/data-validation-x12ac.md)，`DataValidation` 直接保留 `x12ac:list`、`formula1`、`formula2` 的解码文本。各项均可省略，按此顺序至多出现一次。空元素为 `''`，省略为 `undefined`。标准规则不按 `type` 限制列表，也不套用 x14 的互斥规则。列表先于第一公式时两者均保留，反序已实测触发修复，按第 4 级抛出 `INVALID_WORKSHEET`。
  - `DataValidation.alternateContent` 独立保留一个 `mc:AlternateContent`。按 [MCE 约定](../../architecture.md#mcemcalternatecontent建模约定)保存所有选择分支、原始 `Requires`、按前缀顺序解析的 URI 及可选回退。每个分支独立检查相同的顺序与基数，公式须匹配工作表主命名空间。空分支保留 `list`、`formula1`、`formula2` 均为 `undefined` 的对象。
  - 兼容性容器可接在直接声明的 `formula1` 后，也可后接直接声明的 `formula2`。重复容器、嵌套容器、容器出现在直接声明的 `formula2` 后、同一层内重复或乱序均抛出 `INVALID_WORKSHEET`。不同层的同名声明由 [Facade](../facade/README.md#23-数据验证srcfacadeworksheetdata-validationts) 逐字段选择。
- **筛选与排序扩展**：工作表与表格共用[筛选排序扩展规则](../../../research/xlsx/worksheet/auto-filter-cf.md#规范)。`AutoFilter`、`FilterColumn` 与 `SortState` 各自按序保留 `extLst`，校验时区分省略与显式空列表——即使为空，也须位于自动筛选/排序状态末尾，在筛选列中则与标准筛选条件互斥。按第 3 级策略放行 `<autoFilter ref>` 中第三方写出的绝对引用 `$`（如 `"$A$1:$H$1517"`，[绝对引用实测](../../../research/xlsx/worksheet/auto-filter-cf.md#边界输入读取与重存)），Part Model 保留原始 `ref` 文本并记录 `INVALID_VALUE` 诊断（`element: 'autoFilter'`、`attribute: 'ref'`、`rawValue` 为原文；非法 `$` 位置、前导零行号或倒置区间仍抛 `INVALID_CELL_REF`）。
  - 工作表、表格、查询表及嵌套筛选共用 `SortState`。[排序区域实测](../../../research/xlsx/worksheet/auto-filter-cf.md#工作表排序区域简写)中，整行、整列简写符合 XSD 字符串类型，超出 MS-OI29500 的引用语法，按第 2 级读取。沿用绝对引用的第 3 级诊断方式标识此词法偏差：排序相关属性中仅 `sortState/@ref` 接受有序的整行（1–1048576）或整列（A–XFD）简写，保留原文并向所属 Part 记录 `INVALID_VALUE`（`element: 'sortState'`、`attribute: 'ref'`、`rawValue` 为原文）。即使 Excel 会重排倒序端点，仍按左上至右下的约束拒绝倒序。越界简写以及 `sortCondition/@ref` 中的整行、整列简写同样抛 `INVALID_CELL_REF`。
  - 长文本筛选遵循 [MCE 建模约定](../../architecture.md#mcemcalternatecontent建模约定)。替代整列条件的分支保存在 `FilterColumn.alternateContent`，与列上直接声明的条件互斥。列级回退可为空，或声明标准 `filters`、`customFilters` 之一。Excel 重存可能改写回退，读取时保留原声明。
  - 替代部分筛选值时，`Filters.filters` 按文档顺序保留 `FilterEntry`。以 `type` 区分直接值（`filter`）和分支（`alternateContent`），不展开选择或回退。实测中一份交错排列的副本触发恢复提示，无法据此判定所有交错排列均非法。仅含图标等未建模条件的分支通过 `xmlDocument()` 查看。
  - `x14:filter` 与 `x14:customFilter` 的 `val` 按 XSD 的 `ST_Xstring` 解码。正文要求少于 65536 个字符，但 [65535 和 65536 个字符的副本](../../../research/xlsx/worksheet/long-filters.md#边界输入读取与重存)均触发 Excel 恢复提示，无法确定长度边界，因此不按字符数拒收。

## 4. `x14` 工作表扩展（迷你图、数据验证与条件格式）

- **x14 数据验证条数**：MS-XLSX §2.6.3 的 XSD 未设上限，正文限定 65,534 条。[Excel 实测](../../../research/xlsx/worksheet/x14-data-validations.md#扩展规则数量)第 65,535 条触发恢复提示，按第 4 级拒绝。按容器内实际条数判断，`count` 保留声明值。
- **x14 数据验证文本**：[提示和错误文本的长度](../../../research/xlsx/worksheet/x14-data-validations.md#提示和错误文本的长度)在 MS-XLSX §2.6.5 正文中分别受限（`errorTitle` 和 `promptTitle` 各 32 个字符，`error` 225 个，`prompt` 255 个），XSD 的 `ST_Xstring` 未限长。Excel 实测表明，`ST_Xstring` 解码后按 UTF-16 代码单元计数。255 以内按第 2 级保留原值，不记诊断。256 时 Excel 提示恢复，因此超过 255 按第 4 级抛出 `INVALID_WORKSHEET`。此限制只用于 x14 扩展。
- **迷你图（`sparklineGroups`）**：组集合内 `xr2:uid` 要么全省略，要么齐全。MS-XLSX §2.6.7 正文要求互异，XSD 未设唯一键。[Excel 文件及重存副本](../../../research/xlsx/worksheet/x14-sparklines.md#多组使用相同标识)均可出现重复值，按第 2 级保留所有组和原序，不按标识合并，不记诊断。`X14Sparkline.sqref` 经 `XmSqref` 校验单格目标并保留 `edited`/`split`/`adjusted`/`adjust` 四个可选布尔属性（Excel 重存可能删除，需区分省略与 `false`）；组级日期轴与单条数据源公式均保留文本，单行/单列维度语义留给 Facade（[迷你图实测](../../../research/xlsx/worksheet/x14-sparklines.md)）。
- **x14 数据验证（`dataValidations`）**：与标准 `WorksheetPart.dataValidations` 各自保留 `count` 与规则顺序，不按区域拆分或按 `xr:uid` 合并。`X14DataValidation.sqref` 复用 `XmSqref`（允许多区域）。对于 `list` 和 `custom`，按 [MS-XLSX 正文](../../../research/xlsx/worksheet/x14-data-validations.md) 允许 `x12ac:list` 替代 `formula1` 并独立保存于 `list`。
  - [MS-XLSX §2.7.2 与 Excel 重存实测](../../../research/xlsx/worksheet/x14-data-validations.md#失效的目标引用)支持单独的 `#REF!`。仅在判断时去除首尾 XML 空白，保留 `sqref.text` 原文、跟踪属性和公式，不记诊断。与其他项混写或重复出现时违反独占约束，混写实测触发恢复提示，按第 4 级抛出 `INVALID_CELL_REF`。此规则仅用于 x14 数据验证。
  - MS-XLSX §2.6.5 正文按 `type` 和 `operator` 限制公式个数，XSD 允许 `formula1` 和 `formula2` 各自省略。[Excel 实测](../../../research/xlsx/worksheet/x14-data-validations.md#公式个数与类型运算符的组合)中，六种组合均无修复提示，单独声明的 `formula2` 重存后仍在原位。按[第 2 级](../../architecture.md#part-model-校验宽严分级)依元素名保留，不补齐、不记诊断。
- **x14 条件格式（`conditionalFormattings`）**：
  - 同一数据条的声明可分处两地：标准规则 `CfRule.extLst` 保留 `cfRuleId`（`x14:id`），工作表扩展保留 `X14DataBar` 与规则属性；GUID 是否匹配留给 Facade（[数据条实测](../../../research/xlsx/worksheet/x14-data-bars.md)）。
  - **扩展规则优先级**：MS-XLSX §2.6.27 正文要求正整数，XSD 为可选 `xsd:int`。[Excel 重存](../../../research/xlsx/worksheet/x14-differential-formats.md#扩展规则优先级)保留 `0`、静默删除 `-1` 的规则。按[第 2 级](../../architecture.md#part-model-校验宽严分级)，`X14CfRule.priority` 与标准规则共用有符号 32 位整数解析，保留零和负数，不记诊断。非法词法或越界抛出 `INVALID_WORKSHEET`。仅省略时为 `undefined`，由 Facade 按补充数据条配对。
  - **条件格式颜色**：标准与 x14 数据条、色阶共用带工作表诊断上下文的颜色读取器。依据[数据条空白 rgb 实测](../../../research/xlsx/styles/colors.md#空白-rgb-的读取与重存)，按第 3 级保留空串或纯空白原文，每处记一条 `INVALID_VALUE`（`element` 为本地名，如 `color`、`borderColor`，`attribute` 为 `rgb`，`rawValue` 为属性原文）。非空值仍须为 8 位十六进制，否则抛 `INVALID_WORKSHEET`。样式表的 6 位兼容规则不适用于工作表。
  - **条件格式 GUID**：依据[关联 GUID 实测](../../../research/xlsx/worksheet/x14-data-bars.md#关联-guid-的大小写与格式)，按[第 3 级](../../architecture.md#part-model-校验宽严分级)放行仅含字母大小写偏差的 `ST_Guid`。两处均保留原始大小写，每处含小写字母的声明各记一条 `INVALID_VALUE`，`rawValue` 保留含空白的原文。`x14:id` 文本记 `element: 'id'`，省略 `attribute`。`x14:cfRule` 的属性记 `element: 'cfRule'`、`attribute: 'id'`。大写值无诊断，缺花括号、分组错误或含非十六进制字符仍抛 `INVALID_WORKSHEET`。该放行不适用于迷你图组的 `xr2:uid`。
  - **数据条颜色按 XSD 可选读取**：[MS-XLSX §2.6.30 正文](../../../research/xlsx/worksheet/x14-data-bars.md#规范)按优先级和数据条属性限定五种颜色的出现条件，XSD 各允许 0–1 次。[Excel for Mac 六组输入](../../../research/xlsx/worksheet/x14-data-bars.md#颜色节点的省略与额外声明)均无修复弹窗，重存时会改写颜色。按[第 2 级（正文窄于 XSD）](../../architecture.md#part-model-校验宽严分级)，`X14DataBar` 保留显式颜色，省略项为 `undefined`，不产生 `PartDiagnostic`。两个阈值之后的颜色仍须按 XSD 顺序出现，乱序或重复抛出 `INVALID_WORKSHEET`。
  - `X14CfRule.dxf` 复用[样式表 `readDxf`](./styles.md#2-目录结构与子读取器复用)，拒绝未知或非主命名空间直接子元素；色阶、数据条、图标集及缺 `priority` 的规则不得携带内联 `dxf`；非法分量抛 `INVALID_WORKSHEET` 并以 `cause` 保留 `INVALID_STYLES`（[内联差量格式实测](../../../research/xlsx/worksheet/x14-differential-formats.md)）。
  - **按正文收紧基数**：x14 XSD 较宽，此处按 [MS-XLSX §2.6.28](../../../research/xlsx/worksheet/x14-icon-sets.md) 与 [§2.6.29](../../../research/xlsx/worksheet/x14-color-scales.md) 正文校验图标集 3–5 个阈值（自定义时每阈值对应一图标）、色阶 2 或 3 对阈值与颜色；标准规则遵循 ECMA-376，不套用此扩展限制。`X14Cfvo.gte` 仅用于图标集，区分省略与显式 `false`。

### 目标区域与轴界限的声明

以下两处按[第 2 级](../../architecture.md#part-model-校验宽严分级)保留显式声明，省略时为 `undefined`，不记诊断。见[目标区域与迷你图实测](../../../research/xlsx/worksheet/x14-sparklines.md#目标区域与迷你图属性)。

- MS-XLSX §2.6.147 正文要求 `adjusted` 为真时 `adjust` 也为真，XSD 将二者列为独立可选布尔属性。迷你图、数据验证和条件格式的 `xm:sqref` 在后一项省略或为假时均未触发修复。Excel 重存清除标记，读取时保留二者原值。
- §2.6.7 正文只允许自定义轴声明 `manualMin` 和 `manualMax`，XSD 为可选 `double`。轴类型省略、显式为 `individual` 或 `group` 时，Excel 均保留手动界限。线宽仍限 0 至 1584，实测 −1 和 1584.1 均触发修复，按第 4 级拒绝。

## 5. 工作簿连接与查询表（`ConnectionsPart`、`QueryTablePart`）

- **`wb.parts.connections()` → `ConnectionsPart`**：沿工作簿单条内部关系按需加载，缺少关系返回 `undefined`。
  - `Connection` 按两版 XSD 要求 `id`（数值判重）和 `refreshedVersion`（含标记删除的条目），已声明名称按解码字符串区分大小写判重，`type` 按无符号整数保留以兼容数据模型类型码。
  - **`reconnectionMethod` 刻意从宽**：按 XSD `unsignedInt` 读取，省略不补 `1`——正文仅列 1–3，[Excel 重存文件](../../../research/xlsx/connections.md#边界输入读取与重存)出现过 `4`，显式 `0` 同样保留。
  - 按[第 2 级](../../architecture.md#part-model-校验宽严分级)读取 `textPr` 的[文本设置](../../../research/xlsx/connections.md#文本设置)。XSD 比正文宽，`decimal`、`thousands`、`delimiter` 保留解码后的完整字符串，包括空串。`fileType` 和 `characterSet` 可以并存，Transitional 还可声明 `codePage`，Strict 仍禁止该属性。不推断实际编码，不记诊断。母本含外部连接，[分隔符长度与编码组合未实测](../../../research/xlsx/connections.md#未实测范围)。
  - `dbPr`、`olapPr`、`webPr` 和 `parameters` 按[两版 XSD](../../../research/xlsx/connections.md#数据库与-olap)分别读取。沿用[第 2 级](../../architecture.md#part-model-校验宽严分级)处理 Office 特有的长度和数值上限。查询设置能独立检查，保留缺失的本地连接串、URL、单元格表达式及并存的参数值，不判断连接能否刷新或选择实际参数。查询参数的 `double` 未限定为有限数，支持 XSD 特殊字面量，超出双精度范围的数值可读为正负无穷。
  - [Web 表项](../../../research/xlsx/connections.md#web-查询与参数)按原序保留名称、索引和缺失项。连接串、命令和请求正文可能含敏感信息，解析器不执行命令、不访问数据源，字段错误不回显内容。
- **`ws.parts.queryTables()` → `QueryTablePart`**：先按工作表关系顺序读取直接目标，再按 `tableParts` 引用顺序检查各表格 `.rels`（无需解析表格正文，每表至多关联一个查询表），保留重复位置、同路径复用，全部成功后才缓存数组（[查询表实测](../../../research/xlsx/query-table.md)）。
  - `queryTableRefresh` 存在时 `queryTableFields.fields` 可空，`queryTableDeletedFields` 一旦声明必须非空；字段 ID 与已声明名称各自唯一（区分大小写）；排序复用 `SortState`。
  - 数值类型遵循 ECMA-376，不按 Office 长度/上限拒收；按第 2 级保留[后台刷新与字段绑定开关](../../../research/xlsx/query-table.md#规范)各自的布尔值和省略状态。MS-OI29500 §2.1.826–827 的组合限制窄于两版 XSD，即使省略 `dataBound` 也不据此限制 `fillFormulas`，不记诊断。母本含外部连接，[这些开关组合未实测](../../../research/xlsx/query-table.md#未实测范围)。

## 6. 关联实测档案

- 工作簿与基础区块：[workbook.md](../../../research/xlsx/workbook.md) · [workbook-declarations.md](../../../research/xlsx/workbook-declarations.md) · [defined-names.md](../../../research/xlsx/defined-names.md) · [shared-strings.md](../../../research/xlsx/shared-strings.md) · [metadata.md](../../../research/xlsx/metadata.md) · [calc-chain.md](../../../research/xlsx/calc-chain.md) · [doc-props.md](../../../research/xlsx/doc-props.md) · [external-links.md](../../../research/xlsx/external-links.md) · [chartsheet.md](../../../research/xlsx/chartsheet.md) · [comments.md](../../../research/xlsx/comments.md) · [threaded-comments.md](../../../research/xlsx/threaded-comments.md) · [table.md](../../../research/xlsx/table.md)
- 工作表基础与高级区块：[cells.md](../../../research/xlsx/worksheet/cells.md) · [formulas.md](../../../research/xlsx/worksheet/formulas.md) · [dimension.md](../../../research/xlsx/worksheet/dimension.md) · [merge-cells.md](../../../research/xlsx/worksheet/merge-cells.md) · [sheet-format-pr.md](../../../research/xlsx/worksheet/sheet-format-pr.md) · [cols.md](../../../research/xlsx/worksheet/cols.md) · [rows.md](../../../research/xlsx/worksheet/rows.md) · [views-and-page.md](../../../research/xlsx/worksheet/views-and-page.md) · [protection-and-header-footer.md](../../../research/xlsx/worksheet/protection-and-header-footer.md) · [extra-blocks.md](../../../research/xlsx/worksheet/extra-blocks.md)
- 筛选与排序：[auto-filter-cf.md](../../../research/xlsx/worksheet/auto-filter-cf.md) · [long-filters.md](../../../research/xlsx/worksheet/long-filters.md)
