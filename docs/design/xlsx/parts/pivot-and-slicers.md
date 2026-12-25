# 透视表与切片器 Part Model 专题设计

本文档记录 `pivotCaches`、`PivotCacheDefinitionPart`、`PivotCacheRecordsPart`、`PivotTablePart`、`SlicersPart` 与 `SlicerCacheDefinitionPart` 中**超出通用约定**的加载语义、刻意偏离与局部不变量。常规省略、容器与扩展通则见 [../README.md](../README.md#1-三层检查视图与统一通则)，逐字段定义见 `dist/*.d.ts`。

## 1. 透视缓存（引用 · 定义 · 记录）

### 加载粒度与错误隔离
- **工作簿引用**。`WorkbookPart.pivotCaches` 仅保留标准声明，省略时为 `[]`。`WorkbookPart.extLst` 中的 `x14PivotCaches` 和 `x15PivotCaches` 按 URI 忽略大小写识别并保留原文。每个已知扩展须恰有一个对应命名空间的 `pivotCaches`。三类容器出现时均须至少含一条 SpreadsheetML `pivotCache`，保留每项的 `cacheId` 和非空 `rId`。
- **标识唯一性**。`cacheId` 接受 `0`，在标准容器及所有 x14、x15 容器内按数值统一判重，读取工作簿时若发现重复就抛出 `INVALID_WORKBOOK`。[单变量实测确认标准与 x14、标准与 x15、x14 与 x15 三组跨容器重号均触发 Excel 修复提示](../../../research/xlsx/pivot-caches.md#边界输入读取与重存)，按[第 4 级](../../architecture.md#part-model-校验宽严分级)拒收。[时间线引用](./timelines.md) `timelineCachePivotCaches` 单独判重，不参与下列查询。
- **按需加载定义**。读取工作簿时不加载定义或记录。`wb.parts.pivotCacheDefinition(cacheId)` 只沿命中声明的 `rId` 加载定义，未声明返回 `undefined`。其他定义损坏不影响单取。`wb.parts.pivotCacheDefinitions()` 先列标准引用，再按 `extLst` 顺序列出 x14 和 x15 引用，保留容器内顺序及重复目标，全部成功后才缓存数组。两入口按路径复用定义，均不读取记录。依据[工作表来源的重存结果](../../../research/xlsx/pivot-caches.md#边界输入读取与重存)，加载时不按扩展类别限制目标的来源类型或要求额外的版本扩展。
- **按需加载记录**：`wb.parts.pivotCacheRecords(cacheId)` 沿命中定义自身 `.rels` 定位记录 Part，未声明缓存或记录关系返回 `undefined`。零条记录返回 `records: []`，根节点 `count`、定义 `recordCount` 与实际数组长度各自独立保留。每条记录中 `r/x/@v` 为必填无符号共享项索引，内联值子元素 `x/@v` 为可省略的有符号成员属性索引。

### 合并计算来源、字段分组、计算项与缓存扩展
- **合并计算来源（`PivotCacheSource.consolidation`）**：来源类型为 `consolidation` 时按 Office 要求必须携带同名子元素且仅允许在该类型下出现（普通工作表来源仍允许省略子元素）。`pages.fields` 中每字段 `items` 保留重复名称（页项索引对应来源列表，不可用共享项替代）；`rangeSet` 的名称与区域互斥，区域走 A1 校验保留原文，名称/表名按 XSD 读取不套用 Office 长度与字符限制。
- **共享项与字段分组（`cacheFields.fields`）**：`PivotSharedItem` 按元素名区分六类值，`PivotSharedItemFormatting` 描述其中四类可带格式/元组。`PivotFieldGroup` 允许仅声明父字段 `par`；按[Office 约束](../../../research/xlsx/pivot-field-groups.md#规范)，范围与离散分组互斥且出现任一种时要求非空 `groupItems`，省略 `groupBy` 按 `range` 校验且禁止同时声明 `par`。
  - **日期步长刻意从宽**：数值步长须为正数、日期步长须为正整数；因[Excel 重存月份步长](../../../research/xlsx/pivot-field-groups.md#边界输入读取与重存)可达 `32768`/`32769`，按 XSD `double` 读取，不套用 MS-OI29500 的 `< 32768` 上限。日期顺序仅比较两端均为四位公元年份且同时带或同时省略时区的声明。
- **计算项（`calculatedItems`）**：省略为 `undefined`，出现时用 `{ count, items }` 保留至少一项，与透视表格式共用 `PivotArea`（区域错误按所在 Part 报告）。因 Excel 可仅在区域引用中写字段，计算项自身 `field` 省略时不从引用补齐；`formula` 经 `ST_Xstring` 解码保留原文，不做语法校验或求值。
- **[OLAP 层次和维度](../../../research/xlsx/pivot-cache-olap.md)** 使用与计算项相同的 `{ count, items }` 结构。五个可选区块及字段引用按 XSD 允许显式空列表，分组列表出现时不能为空。层次自身的 `count` 单独保留。按[第 2 级](../../architecture.md#part-model-校验宽严分级)采用两版 XSD，分别保留度量和集合标记、全部字段引用。缓存层次及扩展的开关组合不记诊断，缺少可脱离外部连接复现的脱敏母本，桌面往返未实测。按 XSD 保留 KPI 的 `time`、省略的标题、映射属性和有符号组编号，不按 Office 较窄的长度、图标集编号或索引范围拒收，不补齐依赖关联字段的标志。
- **缓存字段与层次的 x15 扩展**分别识别 MDX 唯一名和聚合列。校验同一唯一名列表中的索引不重复，按第 2 级保留非度量宿主的聚合列，不检查关联目标或读取连接。同名的层次扩展按 `x14CacheHierarchy` 和 `x15CacheHierarchy` 区分。
- **x14 命名集**保留四个可选开关和 `setLevels` 的声明计数与原始索引。列表出现时至少有一项。按第 2 级允许 `ignore` 与其他开关同时为真。因 [MS-XLSX 对宿主的要求矛盾](../../../research/xlsx/pivot-cache-olap.md#缓存字段与层次扩展)，不由此扩展限制或推导宿主的 `set`，也不据此丢弃层次。索引按 XSD 有符号整数读取，不校验指向的层次。
- **[元组缓存和计算成员](../../../research/xlsx/pivot-cache-tuples.md)**。缓存定义同时允许同名的布尔属性和子元素。保留 `tupleCache` 属性，用 `tupleCacheData` 表示子元素。下列组合按第 2 级读取，不记诊断。缺少可脱离外部连接复现的 OLAP 母本，桌面往返未实测。开关和内容互不推断。两者与 `calculatedMembers` 均按声明保留，省略为 `undefined`。读取记录要先定位定义，因此定义的结构错误也会从记录入口报告。
  - 元组缓存的值复用共享项读取器，只允许 `m/n/e/s`。按第 2 级独立保留 `fld` 与 `hier`、`culture` 与 `format`。数值按 `xsd:double` 读取，含非有限值。已有共享项和记录入口的校验不变。保留结果计数、特殊索引和排序元组，不核对目标、执行 MDX 或套用服务器格式。
  - `calculatedMembers.items` 仍要求 `name` 和 `mdx`。按第 2 级分别保留 `set`、成员名、层次与父项，不用宿主标记限制 x14 的文件夹和开关。`mdxLong` 与基础 `mdx` 独立保留，不校验占位空格。x14 和 x15 的同名扩展按 URI 分开，未知扩展保留。
  - 按第 2 级分别保留 x14 元组表声明的行列数、列头和每行实际条目。只按直接项构造数组，不按声明值分配空间或补项。替代分支仍保留在 XML Tree。
  - 按第 2 级以 XSD 为准，保留有符号的最大排名、区域标记和文本，不收紧 Office 的数值范围、字符长度、区域列表和矩阵规模。未在 Excel 重存这些边界。
- **透视缓存扩展（`PivotCacheDefinitionPart.extLst`）**：
  - `pivotCacheDefinition` 保留切片器缓存关联的 `pivotCacheId` 与四个可选布尔属性（与工作簿 `cacheId` 独立）。
  - [时间线扩展](./timelines.md) `timelinePivotCacheDefinition` 保留 `timelineData` 和省略状态。
  - [`cacheVersionInfo`](../../../research/xlsx/pivot-cache-version.md) 按样张中的 URI 识别，分别保留刷新所需的 `requiredFeature` 和上次刷新使用的 `lastRefreshFeature`。两组名称均可为空，保留重复项和空白。后一组出现后不再接受前一组。读取时不据此补全 `refreshOnLoad`。
  - [`dataSourceClean`](../../../research/xlsx/pivot-cache-data-source-clean.md) 保留 URI 与布尔声明：因 Excel 重存会将显式假值与空元素均改写为真，读取器区分缺失扩展（无条目）、空元素（保留条目且 `value: undefined`）与显式 `0`/`false`（`false`）；已知 URI 下须恰有一个目标元素，拒绝子元素与非布尔非空文本。该标记不能用来证明缓存记录已同步。

## 2. 透视表定义（`PivotTablePart`）

- **[工作簿透视表引用](../../../research/xlsx/pivot-table.md#工作簿级透视表引用)**。`WorkbookPart.extLst` 按 URI 忽略大小写识别 `X15PivotTableReferencesExtension`（`type: 'pivotTableReferences'`），保留 URI 原文。每个扩展须恰含一个 `x15:pivotTableReferences`，其中至少一项 `x15:pivotTableReference`，每项须为空元素并带去除首尾 XML 空白后非空的 `r:id`。按序保留 `rId` 原文及重复项。结构错误报 `INVALID_WORKBOOK`，读取声明时不查关系。
- **工作簿按需加载**。`wb.parts.pivotTables()` 按扩展及容器内的声明顺序解析工作簿自身的内部 `pivotTable` 关系。未声明时返回 `[]`，不枚举工作簿关系或工作表透视表。保留重复位置，按规范化路径复用实例，全部成功后缓存数组。关系缺失、类型错误或外部目标报 `INVALID_PIVOT_TABLE` 并指向工作簿，目标缺失或定义声明非法则指向目标路径，XML 语法错误沿用底层 `XmlError` 透出。该入口仅读取引用的定义，不检查非工作表透视表的跨部件约束，不要求同时声明 x15 缓存，也不改变缓存查询。
- **按需加载与基础结构**：`ws.parts.pivotTables()` 按工作表关系顺序加载内部目标，保留重复引用、同路径复用、全部成功后缓存数组。`PivotLocation.ref` 保留原文不随报表筛选项扩大，并按第 3 级策略放行第三方写出的绝对引用 `$`（如 `"$A$3:$I$9"`，保留原文并记录 `INVALID_VALUE` 诊断（`element: 'location'`、`attribute: 'ref'`、`rawValue` 为原文），[透视表实测](../../../research/xlsx/pivot-table.md#边界输入读取与重存)）。字段与项目集合省略为 `undefined`、显式容器至少一项；轴项目 `x` 用数组区分无 `x`、空 `<x/>` 与显式 `<x v="0"/>`；允许多个值字段引用同一 `fld`。
- **自动排序范围**。`PivotField.autoSortScope` 省略时为 `undefined`，出现时必须有且仅有一个 `pivotArea`。区域与格式区块共用 `PivotArea`，保留字段和项索引，不从 `sortType` 或 `rankBy` 补全[排序范围](../../../research/xlsx/pivot-table.md#自动排序范围)。
- **[OLAP 层次与轴引用](../../../research/xlsx/pivot-hierarchies.md)**。层次、行轴和列轴分别保留计数与有序条目。三种容器省略时为 `undefined`，出现时至少一项。校验同轴引用唯一。按第 2 级分别保留成员属性名称与位置字段，允许 x14 层次扩展与宿主成员、成员属性、标题及显示属性并存，不记诊断，仍拒绝重复的同类扩展。缺少可脱离外部连接复现的 OLAP 母本，这些组合未实测。按规范原文匹配扩展 URI，不调整分隔符。按 XSD 读取标题、计数、有符号引用及布尔值，保留 `ignore` 省略和显式假值，未强制正文的标志取值组合。成员分组不合并，不据筛选标志判断可见性，不验证索引目标、创建版本与缓存字段的对应关系。
- **高级筛选与整日筛选扩展（`filters`）**：仅表示高级筛选（省略为 `undefined`，空容器为 `[]`），每条规则 `autoFilter` 复用工作表自动筛选模型（内层非法区域沿用 `INVALID_CELL_REF`）。`PivotFilter.extLst` 按 URI 忽略大小写识别[整日筛选](../../../research/xlsx/pivot-filters.md#整日筛选)（恰一个 `x15:pivotFilter`，`useWholeDay` 必填），Part 层校验当前筛选类型能否开启该属性，不改写日期上界。
- **格式区域（`formats`、`conditionalFormats`、`chartFormats`）**：三者与区域内 `references` 省略为 `undefined`、出现时至少一项；`PivotConditionalFormat` 必带 `pivotAreas`（其中可无区域）。`PivotArea.field` 保留有符号值（最小 `-2`），`PivotAreaReference.field` 保留无符号值（含 `4294967294`）。局部校验仅用默认值判定约束：`dataOnly`（默认真）与 `labelOnly` 互斥；`cacheIndex` 为真时显式 `fieldPosition < 256`；条件格式 `scope` 为 `selection`（默认）或 `data` 时，显式 `type` 仅允许 `all` 或 `none`。保留 `topEnd` 与 Transitional 特有 `topRight` 原写法；普通格式 `action` 接受 `drill` 与 `formula`。
- **透视表定义与布局扩展（`PivotTablePart.extLst`）**：`pivotTableDefinition`（x14）字符串经 `ST_Xstring` 解码后按 Unicode 码点检长，三个可选子区块仅检直接子元素命名空间/顺序/基数（内容经 `xmlDocument()` 查看）；`pivotTableDefinition16`（x16）按文件大写首字母保留布局默认值，区分空声明与扩展缺失，不回填到现有字段（[布局扩展实测](../../../research/xlsx/pivot-layout.md)）。
- **[字段列表设置](../../../research/xlsx/pivot-field-list.md)**。在 `PivotTablePart.extLst` 中以 `type === 'pivotTableUISettings'` 读取 x15 设置。按正文的 `ST_Xstring` 解码 `sourceDataName`，按原文读取各对象的 `name`。`activeTabTopLevelEntities` 按出现顺序保留对象。按 XSD 允许省略 `type`，显式值按无符号整数读取，不按正文的 0 和 1 拒收其他数值。省略的类型和 `relNeededHidden` 保持 `undefined`。不查找连接、表格或维度。外层扩展须匹配宿主命名空间。内层未知扩展留在设置自己的 `extLst`，列表项使用宿主版本或 x15 XSD 引用的 Transitional，单个列表不混用。未建模的替代分支经所属部件的 XML Tree 核查。已知 URI 的载荷、结构或属性损坏在加载透视表时抛出 `INVALID_PIVOT_TABLE`。

## 3. 切片器（引用 · 视图 · 缓存）

- **宿主引用**：按宿主与 URI 忽略大小写分派并保留原文。工作簿 `slicerCaches` 保留 x14 或 x15 容器 `namespace`，工作表 `slicerList` 使用 x14 容器，两者均按序保留至少一项 `rId`（含重复项），不加载目标。绘图中的切片器视图引用见 [./drawing-and-controls.md](./drawing-and-controls.md#1-绘图drawingpart与图表按需加载)。
- **切片器视图（`ws.parts.slicers()` → `SlicersPart`）**：沿工作表 `slicerList` 读取，保留重复位置，全部成功后缓存。每份视图至少一项；同一文件内 `xr10:uid` 要么全省略，要么齐全且互异。工作簿范围的名称/UID 唯一性与缓存/样式引用留给 Facade。
- **切片器缓存（`wb.parts.slicerCaches()` → `SlicerCacheDefinitionPart`）**：仅读取工作簿扩展列出的缓存（独立于工作表视图）。`data` 省略为 `undefined`：普通透视表 `tabular` 分支保留声明计数、成员顺序、索引 `x` 与 `s`/`nd` 标记；普通表格来源位于 `extLst` 的 `tableSlicerCache` 分支。
  - [OLAP 数据](../../../research/xlsx/slicer-cache.md#olap-缓存和选中项)的 `levels` 与 `selections` 分别保留声明计数和条目。层级的 `count` 不等于已缓存的成员数时仍保留。区分省略范围与显式空列表，不按索引分配数组或补齐成员。成员与选中项的祖先各自按原序读取，不查询数据源。
  - MS-XLSX §2.6.74 与 §2.6.85 正文禁止在 `crossFilter="none"` 时声明成员的 `nd`，XSD 为可选布尔属性。[普通缓存实测](../../../research/xlsx/slicer-cache.md#关闭交叉筛选时的无数据标记)中显式真假值均无修复提示，重存保留真值、省略假值。OLAP 未实测，仓内没有带对应数据源的脱敏母本。两类缓存均按[第 2 级](../../architecture.md#part-model-校验宽严分级)保留 `true`、`false` 与 `undefined`，不记诊断，不据此推断成员可见性。
  - 两类缓存的 `nd` 均只接受 `true`、`false`、`1`、`0`。OLAP 的所有模式和普通缓存的 `crossFilter="none"` 只裁剪 XML 空白，普通缓存其他模式（含省略）使用 `String.trim()` 裁剪首尾空白。普通缓存的合成副本中 `nd="2"` 无弹窗但重存消失，缺少第 3 级所需的真实第三方样本，仍抛出 `INVALID_SLICER_CACHE`。
  - 按 XSD 要求层级显式写出 `count`。对唯一名和标题长度、起点为整千及每段最多千项等正文限制按基础类型读取。非常规替代分支留给 XML Tree。必需的列表或数据源仅出现在替代分支时不生成直接声明。
  - 根扩展按 URI 和载荷区分附加透视表与隐藏无数据项。附加引用不并入根下的 `pivotTables`，保留 `tabId`，按解码后的名称检查重复。隐藏扩展的层级数和各层级的隐藏项数互不推算。附加引用只有构造验证。

## 4. 实测档案索引

- 透视缓存与透视表：[pivot-caches.md](../../../research/xlsx/pivot-caches.md) · [pivot-cache-definition.md](../../../research/xlsx/pivot-cache-definition.md) · [pivot-cache-olap.md](../../../research/xlsx/pivot-cache-olap.md) · [pivot-cache-tuples.md](../../../research/xlsx/pivot-cache-tuples.md) · [pivot-cache-records.md](../../../research/xlsx/pivot-cache-records.md) · [pivot-field-groups.md](../../../research/xlsx/pivot-field-groups.md) · [pivot-consolidation.md](../../../research/xlsx/pivot-consolidation.md) · [pivot-calculated-items.md](../../../research/xlsx/pivot-calculated-items.md) · [pivot-cache-data-source-clean.md](../../../research/xlsx/pivot-cache-data-source-clean.md) · [pivot-cache-version.md](../../../research/xlsx/pivot-cache-version.md) · [pivot-table.md](../../../research/xlsx/pivot-table.md) · [pivot-hierarchies.md](../../../research/xlsx/pivot-hierarchies.md) · [pivot-filters.md](../../../research/xlsx/pivot-filters.md) · [pivot-formats.md](../../../research/xlsx/pivot-formats.md) · [pivot-field-list.md](../../../research/xlsx/pivot-field-list.md) · [pivot-layout.md](../../../research/xlsx/pivot-layout.md)
- 切片器：[slicer-references.md](../../../research/xlsx/slicer-references.md) · [slicers.md](../../../research/xlsx/slicers.md) · [slicer-cache.md](../../../research/xlsx/slicer-cache.md)
