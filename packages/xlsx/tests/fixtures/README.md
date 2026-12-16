# XLSX 测试样张

## 归档规则

新增或替换文件先确认被验证的内容由谁写出，再选择目录。移动文件时同步更新清单、测试和研究文档。

| 来源目录 | 判定条件 |
| --- | --- |
| `excel-native` | 由 Excel 创建并写出目标内容，包括通过 Excel 对象模型制样。后续只用 Excel 编辑仍归原生 |
| `excel-resaved` | 人工或第三方输入经 Excel 实际保存后的输出。保留原输入来源、母本和编辑动作 |
| `synthetic` | 直接构造 OOXML 或编辑任何母本的 XML、关系、包结构。重存后再次手改也归此类 |
| `third-party` | 由其他库或软件直接生成。注明生成工具及版本，外部取得的文件另记上游出处和复用许可 |

只用 Excel 打开、读取或截图不改变来源。仅脱敏与验证无关的信息也不改变分类。下载渠道、文件名和文档属性都不足以证明生成器。新文件先核实再入库，历史文件缺少依据时标记“来源待核实”，无法确定分类的暂留原位。

### 路径和命名

- 按 `来源/功能域/场景.xlsx` 归档。跨域样张只存一份，其他测试复用。保留原始扩展名。
- 场景名用小写英文和连字符，写清对象与区分条件。省去来源后缀、临时编号、日期和无说明的缩写。
- 输入与直接重存件保持同一功能域和文件名，如 `synthetic/styles/row-column-intersection.xlsx` 和 `excel-resaved/styles/row-column-intersection.xlsx`。同名冲突时追加编辑动作、生成器短名或其他区分条件。
- 优先保留原生件、有独立证据价值的重存件和可复用的边界输入。单属性变化优先在测试中基于母本构造。

### 登记与核对

每个文件在对应来源表中占一行，首列链接到样张。记录生成工具与版本、母本与主要改动、覆盖规则。同组共用信息可在表前说明。库内母本使用相对链接，未入库的母本说明构造方式。测试核对首列路径与实际文件一一对应。

以下 Excel 制样与重存使用 Microsoft Excel for Mac 16.115.3（build 16.115.26112915）。人工输入由脚本直接修改 OOXML。脱敏范围包括作者、最后修改人及本机路径，外部链接和批注中的替换见对应条目。

## Excel 原生（`excel-native`）

| 文件 | 覆盖规则 | 研究档案 |
| --- | --- | --- |
| [`excel-native/drawing/chart-sheet.xlsx`](./excel-native/drawing/chart-sheet.xlsx) | 含 Excel 原生图表工作表 `ChartTab`（`xl/chartsheets/sheet1.xml`，含 `<sheetViews>`、`<pageMargins>`、`<pageSetup orientation="landscape" blackAndWhite="1" draft="1"/>`、`<headerFooter>` 与 `<drawing>`） | [chartsheet.md](../../../../docs/research/xlsx/chartsheet.md) |
| [`excel-native/drawing/charts.xlsx`](./excel-native/drawing/charts.xlsx) | 含 4 个真 Excel 图表 Part（`chart1..4.xml`：簇状柱形图含标题/底部图例/系列数据标签、带标记折线图、饼图与 XY 散点图） | [chart.md](../../../../docs/research/drawingml/chart.md) |
| [`excel-native/drawing/shapes-chart-picture.xlsx`](./excel-native/drawing/shapes-chart-picture.xlsx) | 含 Excel 原生的工作表绘图 `xl/drawings/drawing1.xml`（矩形形状 `<xdr:sp>` 与 `<xdr:txBody>`、嵌入式图表 `<xdr:graphicFrame>`、嵌入式 PNG 图片 `<xdr:pic>` 与 `xl/media/image1.png`） | [drawing.md](../../../../docs/research/xlsx/drawing.md) |
| [`excel-native/styles/alignment-protection.xlsx`](./excel-native/styles/alignment-protection.xlsx) | 含居中顶对齐换行、缩进、缩小字体填充、45°/`-30°`（`120`）/竖排（`255`）文字旋转、解锁隐藏公式以及 42 条 `<cellStyleXfs>` 与本地化 `<cellStyles>` | [styles/xfs.md](../../../../docs/research/xlsx/styles/xfs.md) |
| [`excel-native/styles/borders.xlsx`](./excel-native/styles/borders.xlsx) | 含默认空侧边 `<left/>`、四边混合线型与颜色（`mediumDashed`/`thick`/`thin`/`double`）、上/下/双对角线与 `indexed="64"` 系统色 | [styles/borders.md](../../../../docs/research/xlsx/styles/borders.md) |
| [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx) | 先列后行的交点格式 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-native/styles/conditional-table-formats.xlsx`](./excel-native/styles/conditional-table-formats.xlsx) | 含表格（`TableStyleMedium9`）与条件格式差量样式 `<dxf>`（`<b/>` + `<i val="0"/>` + 省略 `patternType` 的 `<bgColor>`）及 `<tableStyles>` 默认样式声明 | [styles/dxfs-table-styles.md](../../../../docs/research/xlsx/styles/dxfs-table-styles.md) |
| [`excel-native/styles/direct-references.xlsx`](./excel-native/styles/direct-references.xlsx) | 同一张表中的 B:C 列、第 4 行与 D1 共享 XF 1，B4 引用粗斜体 XF 2，E1 省略样式，F1 引用自定义数字格式。显式零索引副本由测试构造 | [styles/direct.md](../../../../docs/research/xlsx/styles/direct.md) |
| [`excel-native/styles/fills.xlsx`](./excel-native/styles/fills.xlsx) | 含保留项 `none`/`gray125`、主题色 + `tint` 填充、RGB 纯色填充、前景/背景双色 `gray125` 与 `lightTrellis` 图案填充 | [styles/fills.md](../../../../docs/research/xlsx/styles/fills.md) |
| [`excel-native/styles/fonts.xlsx`](./excel-native/styles/fonts.xlsx) | 含 Arial 14pt 粗斜体红字、删除线、单/双/单双会计下划线、上标与下标及主题字体，验证 `<fonts>` 全属性与非固定子元素顺序 | [styles/fonts.md](../../../../docs/research/xlsx/styles/fonts.md) |
| [`excel-native/styles/merged-cell-formats.xlsx`](./excel-native/styles/merged-cell-formats.xlsx) | 合并区域内逐格写入的独立格式 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-native/styles/number-formats.xlsx`](./excel-native/styles/number-formats.xlsx) | 含内建数字格式 `#,##0.00`（`numFmtId="4"`，省略于 `<numFmts>`）与 3 条自定义数字格式（`numFmtId` 176/177/178），验证 `<numFmts>` 解析与 `ST_Xstring` 格式串 | [styles/num-fmts.md](../../../../docs/research/xlsx/styles/num-fmts.md) |
| [`excel-native/styles/order-cell-column-row.xlsx`](./excel-native/styles/order-cell-column-row.xlsx) | 依次设置单元格、列、行格式后的交点 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/order-cell-row-column.xlsx`](./excel-native/styles/order-cell-row-column.xlsx) | 依次设置单元格、行、列格式后的交点 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/order-column-cell-row.xlsx`](./excel-native/styles/order-column-cell-row.xlsx) | 依次设置列、单元格、行格式后的交点 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx) | 依次设置列、行、单元格格式后的交点 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/order-row-cell-column.xlsx`](./excel-native/styles/order-row-cell-column.xlsx) | 依次设置行、单元格、列格式后的交点 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/order-row-column-cell.xlsx`](./excel-native/styles/order-row-column-cell.xlsx) | 依次设置行、列、单元格格式后的交点 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/report-formats.xlsx`](./excel-native/styles/report-formats.xlsx) | 表头、日期、金额、百分比、合计和删除线 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`excel-native/styles/row-before-column.xlsx`](./excel-native/styles/row-before-column.xlsx) | 先行后列的交点格式 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-native/tables/comments-and-totals.xlsx`](./excel-native/tables/comments-and-totals.xlsx) | 含 2 条单元格批注（含 `_x000D_` 换行，作者名已脱敏为 `fixture`）与带汇总行（`totalsRowCount="1"`、`totalsRowFunction="sum"`）的 `OrdersTable` 表格 | [table.md](../../../../docs/research/xlsx/table.md)、[comments.md](../../../../docs/research/xlsx/comments.md) |
| [`excel-native/workbook/defined-names.xlsx`](./excel-native/workbook/defined-names.xlsx) | 含工作簿级命名区域（`SalesTotal`）、隐藏常量（`HiddenConst`）与工作表级局部名称（`LocalRate`，`localSheetId="0"`） | [defined-names.md](../../../../docs/research/xlsx/defined-names.md) |
| [`excel-native/workbook/document-properties.xlsx`](./excel-native/workbook/document-properties.xlsx) | 含 Excel 原生设置的 `docProps/core.xml`（`title`/`subject`/`creator`/`keywords`/`description`/`category`/`modified`）与 `docProps/app.xml`（`Application`/`Company`/`Manager`/`HeadingPairs`/`TitlesOfParts`/`AppVersion`） | [core-properties.md](../../../../docs/research/opc/core-properties.md)、[doc-props.md](../../../../docs/research/xlsx/doc-props.md) |
| [`excel-native/workbook/dynamic-array-metadata.xlsx`](./excel-native/workbook/dynamic-array-metadata.xlsx) | 含 Excel 原生动态数组公式 `=SEQUENCE(3,1)` 产出的 `xl/metadata.xml`（`XLDAPR`、`futureMetadata`、`cellMetadata`、`cm="1"`）与 `xl/calcChain.xml` | [metadata.md](../../../../docs/research/xlsx/metadata.md)、[calc-chain.md](../../../../docs/research/xlsx/calc-chain.md) |
| [`excel-native/workbook/external-links.xlsx`](./excel-native/workbook/external-links.xlsx) | 含 Excel 原生外部工作簿引用（`workbook.xml` `<externalReferences>`、`xl/externalLinks/externalLink1.xml` 缓存 `<sheetNames>`/`<definedNames>`/`<sheetDataSet>` 与 `xxl21:alternateUrls`，外部绝对路径已脱敏为 `/fixture/extsource.xlsx`） | [external-links.md](../../../../docs/research/xlsx/external-links.md)、[workbook.md](../../../../docs/research/xlsx/workbook.md) |
| [`excel-native/workbook/sheets-and-chart-tabs.xlsx`](./excel-native/workbook/sheets-and-chart-tabs.xlsx) | 含 `Summary`（`visible`）、`HiddenSheet`（`hidden`）、`VeryHiddenSheet`（`veryHidden`）与 `ChartTab`（`chartsheet`），验证 `<sheets>` 顺序、`chartsheet` 过滤、非连续 `sheetId`/`rId` 与 `date1904 = false` | [workbook.md](../../../../docs/research/xlsx/workbook.md) |
| [`excel-native/workbook/structure-protection.xlsx`](./excel-native/workbook/structure-protection.xlsx) | 含 Excel 原生 SHA-512 `<workbookProtection>`（`lockStructure="1"`、`workbookAlgorithmName`/`workbookHashValue`/`workbookSaltValue`/`workbookSpinCount`）与 `<fileVersion>` | [workbook.md](../../../../docs/research/xlsx/workbook.md) |
| [`excel-native/worksheet/cell-values.xlsx`](./excel-native/worksheet/cell-values.xlsx) | 含数值（省略 `t`）、布尔 `1`/`0`、普通字符串、字面量文本 `"#DIV/0!"`（`t="s"`）与真实错误公式 `=1/0` / `=NA()`（`t="e"`）以及仅加粗的空单元格（自闭合 `<c s="2"/>`） | [worksheet/cells.md](../../../../docs/research/xlsx/worksheet/cells.md) |
| [`excel-native/worksheet/formulas.xlsx`](./excel-native/worksheet/formulas.xlsx) | 含普通数值公式、返回字符串的公式（`t="str"`）、返回空字符串的公式（`t="str"` + `<v/>`）、返回布尔的公式（`t="b"`）、共享公式主/从格（`C1:C4`）与多格数组公式（`D1:D2`） | [worksheet/formulas.md](../../../../docs/research/xlsx/worksheet/formulas.md) |
| [`excel-native/worksheet/links-filters-validation.xlsx`](./excel-native/worksheet/links-filters-validation.xlsx) | 含外部与工作簿内部超链接、AutoFilter 列筛选（`filterMode="1"`）及列表/整数区间数据验证（含输入提示与错误提示） | [worksheet/hyperlinks-dv-tables.md](../../../../docs/research/xlsx/worksheet/hyperlinks-dv-tables.md) |
| [`excel-native/worksheet/merged-cells.xlsx`](./excel-native/worksheet/merged-cells.xlsx) | 含无合并工作表（省略 `<mergeCells>`）与横向（`A1:C1`）、纵向（`A3:A5`）、二维块（`C3:E5`）合并区域 | [worksheet/merge-cells.md](../../../../docs/research/xlsx/worksheet/merge-cells.md) |
| [`excel-native/worksheet/protection-header-footer.xlsx`](./excel-native/worksheet/protection-header-footer.xlsx) | 含 SHA-512 工作表保护（`algorithmName`/`hashValue`/`saltValue`/`spinCount`、`formatCells="0"`）及页眉页脚（`<oddHeader>`/`<oddFooter>`） | [worksheet/protection-and-header-footer.md](../../../../docs/research/xlsx/worksheet/protection-and-header-footer.md) |
| [`excel-native/worksheet/rows-and-columns.xlsx`](./excel-native/worksheet/rows-and-columns.xlsx) | 含默认空白工作表与自定义列宽、合并相邻列（`B:C`）、隐藏列、AutoFit、列/行分组、整列/整行样式、自定义行高、隐藏行及不含单元格的空 `<row>` | [worksheet/sheet-format-pr.md](../../../../docs/research/xlsx/worksheet/sheet-format-pr.md)、[worksheet/cols.md](../../../../docs/research/xlsx/worksheet/cols.md)、[worksheet/rows.md](../../../../docs/research/xlsx/worksheet/rows.md) |
| [`excel-native/worksheet/shared-strings.xlsx`](./excel-native/worksheet/shared-strings.xlsx) | 含重复共享字符串、前后空白（`xml:space="preserve"`）、换行文本与部分加粗富文本（首段省略 `<rPr>`） | [shared-strings.md](../../../../docs/research/xlsx/shared-strings.md) |
| [`excel-native/worksheet/sparkline-lines.xlsx`](./excel-native/worksheet/sparkline-lines.xlsx) | Excel 原生插入一组两条折线迷你图，验证默认属性省略、颜色与单格目标 | [worksheet/x14-sparklines.md](../../../../docs/research/xlsx/worksheet/x14-sparklines.md) |
| [`excel-native/worksheet/used-range.xlsx`](./excel-native/worksheet/used-range.xlsx) | 含空表（`A1`）、单格非 `A1`（`C4`）、稀疏多格（`B2:E7`）及合并与纯样式空单元格共同决定范围（`B2:F5`） | [worksheet/dimension.md](../../../../docs/research/xlsx/worksheet/dimension.md) |
| [`excel-native/worksheet/views-and-page-setup.xlsx`](./excel-native/worksheet/views-and-page-setup.xlsx) | 含红色标签页颜色、冻结首行首列窗格（`frozenSplit`）、隐藏网格线、125% 缩放、横向打印缩放与自定义页边距 | [worksheet/views-and-page.md](../../../../docs/research/xlsx/worksheet/views-and-page.md) |

## 人工输入（`synthetic`）

| 文件 | 母本与处理 | 覆盖规则 | 研究档案 |
| --- | --- | --- | --- |
| [`synthetic/styles/adjacent-columns.xlsx`](./synthetic/styles/adjacent-columns.xlsx) | [`synthetic/styles/unmerged-cell-coordinates.xlsx`](./synthetic/styles/unmerged-cell-coordinates.xlsx)，设置相邻列区间 | 列范围边界 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/border-only-explicit-zero.xlsx`](./synthetic/styles/border-only-explicit-zero.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，边框之外的组件索引设为零 | 显式零 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/border-only-omitted-ids.xlsx`](./synthetic/styles/border-only-omitted-ids.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，只保留边框引用 | 缺省组件 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/cell-record-variants.xlsx`](./synthetic/styles/cell-record-variants.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，替换三行单元格及行标记 | 缺失与空记录 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/cell-value-types.xlsx`](./synthetic/styles/cell-value-types.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，替换为文本、布尔值、公式等不同类型 | 省略样式索引 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/column-overlap-omitted-style.xlsx`](./synthetic/styles/column-overlap-omitted-style.xlsx) | [`synthetic/styles/overlapping-columns.xlsx`](./synthetic/styles/overlapping-columns.xlsx)，省略末条列声明的样式索引 | 隐式默认 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/column-overlap-zero-style.xlsx`](./synthetic/styles/column-overlap-zero-style.xlsx) | [`synthetic/styles/overlapping-columns.xlsx`](./synthetic/styles/overlapping-columns.xlsx)，末条列声明显式引用零 | 显式默认 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/disabled-row-style.xlsx`](./synthetic/styles/disabled-row-style.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，删除 D4 并禁用行格式 | 列样式回退 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/empty-cell-zero-style.xlsx`](./synthetic/styles/empty-cell-zero-style.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，将 D4 改成显式零的空记录 | 显式默认 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/empty-cell.xlsx`](./synthetic/styles/empty-cell.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，将 D4 改成无索引空记录 | 空单元格 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/hidden-sparse-cells.xlsx`](./synthetic/styles/hidden-sparse-cells.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，设置隐藏行列和稀疏单元格 | 隐藏行列的格式 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/identical-column-ranges.xlsx`](./synthetic/styles/identical-column-ranges.xlsx) | [`synthetic/styles/overlapping-columns.xlsx`](./synthetic/styles/overlapping-columns.xlsx)，设置相同列范围 | 重复区间 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/merged-cell-coordinates.xlsx`](./synthetic/styles/merged-cell-coordinates.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，替换行列和单元格并添加合并区域 | 合并区域逐格查询 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/missing-cell-xfs.xlsx`](./synthetic/styles/missing-cell-xfs.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，删除样式表中的单元格 XF 集合。工作表范围从 A1:G4 改为 A1:B1，移除行列样式，A1 写入 7，B1 为空记录，C1 无记录 | 缺少默认 XF | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/missing-cell.xlsx`](./synthetic/styles/missing-cell.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，删除 D4 记录 | 启用行样式 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/missing-styles-part.xlsx`](./synthetic/styles/missing-styles-part.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，删除样式表、关系和内容类型声明。工作表范围从 A1:G4 改为 A1:B1，移除行列样式，A1 写入 7，B1 为空记录，C1 无记录 | 缺少样式表 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/nested-columns.xlsx`](./synthetic/styles/nested-columns.xlsx) | [`synthetic/styles/overlapping-columns.xlsx`](./synthetic/styles/overlapping-columns.xlsx)，在区间内插入单列样式 | 嵌套区间 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/omitted-fill.xlsx`](./synthetic/styles/omitted-fill.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，删除填充索引和标记 | 填充缺省 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/omitted-font.xlsx`](./synthetic/styles/omitted-font.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，删除字体索引和标记 | 字体缺省 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/omitted-row-components.xlsx`](./synthetic/styles/omitted-row-components.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，替换三行记录并省略部分行 XF组件 | 行格式缺省组件 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/overlapping-columns-reversed.xlsx`](./synthetic/styles/overlapping-columns-reversed.xlsx) | [`synthetic/styles/unmerged-cell-coordinates.xlsx`](./synthetic/styles/unmerged-cell-coordinates.xlsx)，交换交叠区间顺序 | 反向覆盖 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/overlapping-columns-with-rows.xlsx`](./synthetic/styles/overlapping-columns-with-rows.xlsx) | [`excel-native/styles/order-column-row-cell.xlsx`](./excel-native/styles/order-column-row-cell.xlsx)，替换三行记录并追加交叠列 | 行列优先级 | [组件规则](../../../../docs/research/xlsx/styles/coordinate-spec.md#组件取值) |
| [`synthetic/styles/overlapping-columns.xlsx`](./synthetic/styles/overlapping-columns.xlsx) | [`synthetic/styles/unmerged-cell-coordinates.xlsx`](./synthetic/styles/unmerged-cell-coordinates.xlsx)，设置交叠区间 | 交叠列的覆盖顺序 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/row-column-intersection.xlsx`](./synthetic/styles/row-column-intersection.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，改写工作表范围、列、行与单元格记录 | 行样式开关、空记录与显式零 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`synthetic/styles/unmerged-cell-coordinates.xlsx`](./synthetic/styles/unmerged-cell-coordinates.xlsx) | [`excel-native/styles/column-before-row.xlsx`](./excel-native/styles/column-before-row.xlsx)，替换行列和单元格，保留未合并状态 | 合并前的坐标格式 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |

## Excel 重存（`excel-resaved`）

| 文件 | 母本与处理 | 覆盖规则 | 研究档案 |
| --- | --- | --- | --- |
| [`excel-resaved/styles/merged-cell-coordinates.xlsx`](./excel-resaved/styles/merged-cell-coordinates.xlsx) | [`synthetic/styles/merged-cell-coordinates.xlsx`](./synthetic/styles/merged-cell-coordinates.xlsx)，Excel 直接重存 | 合并区域逐格查询的重存结果 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-resaved/styles/missing-cell-xfs.xlsx`](./excel-resaved/styles/missing-cell-xfs.xlsx) | [`synthetic/styles/missing-cell-xfs.xlsx`](./synthetic/styles/missing-cell-xfs.xlsx)，Excel 直接重存 | 缺少默认 XF 的重存结果 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-resaved/styles/missing-styles-part.xlsx`](./excel-resaved/styles/missing-styles-part.xlsx) | [`synthetic/styles/missing-styles-part.xlsx`](./synthetic/styles/missing-styles-part.xlsx)，Excel 直接重存 | 缺少样式表的重存结果 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-resaved/styles/overlapping-columns.xlsx`](./excel-resaved/styles/overlapping-columns.xlsx) | [`synthetic/styles/overlapping-columns.xlsx`](./synthetic/styles/overlapping-columns.xlsx)，Excel 直接重存 | 交叠列的覆盖顺序的重存结果 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-resaved/styles/row-column-intersection.xlsx`](./excel-resaved/styles/row-column-intersection.xlsx) | [`synthetic/styles/row-column-intersection.xlsx`](./synthetic/styles/row-column-intersection.xlsx)，Excel 直接重存 | 空记录与 XF 重编号 | [坐标规则](../../../../docs/research/xlsx/styles/coordinate-spec.md) |
| [`excel-resaved/workbook/custom-properties.xlsx`](./excel-resaved/workbook/custom-properties.xlsx) | 人工构造 5 种类型的自定义文档属性后重存 | 含 Excel 打开并重存的 `docProps/custom.xml`（覆盖 `vt:lpwstr`/`vt:i4`/`vt:r8`/`vt:bool`/`vt:filetime` 与 `fmtid`/`pid`） | [doc-props.md](../../../../docs/research/xlsx/doc-props.md) |
| [`excel-resaved/worksheet/print-breaks-and-ranges.xlsx`](./excel-resaved/worksheet/print-breaks-and-ranges.xlsx) | 原始来源待核实，已确认含保护区域、排序和分页等声明的输入经 Excel 重存 | 含 `<protectedRanges>`、顶层 `<sortState>`、顶层 `<phoneticPr>`、`<printOptions>`、`<rowBreaks>`/`<colBreaks>` 与 `<ignoredErrors>` | [worksheet/extra-blocks.md](../../../../docs/research/xlsx/worksheet/extra-blocks.md) |
| [`excel-resaved/worksheet/rich-text.xlsx`](./excel-resaved/worksheet/rich-text.xlsx) | 人工注入富文本、注音及内联字符串后重存 | 含多段富文本 `<rPr>`（粗斜体、删除线、单/双下划线、上/下标、outline/shadow/extend、RGB 与主题色 `tint`）及东亚注音 `<rPh>` / `<phoneticPr>` | [shared-strings.md](../../../../docs/research/xlsx/shared-strings.md) |
| [`excel-resaved/worksheet/sparkline-groups.xlsx`](./excel-resaved/worksheet/sparkline-groups.xlsx) | [制样脚本](../../../../docs/research/xlsx/worksheet/probe-sparklines.py) 用 XlsxWriter 3.2.9 生成三组迷你图，经 Excel 重存 | 跨表日期轴、柱形与盈亏迷你图、组顺序与标识 | [worksheet/x14-sparklines.md](../../../../docs/research/xlsx/worksheet/x14-sparklines.md) |
| [`excel-resaved/worksheet/threaded-comments.xlsx`](./excel-resaved/worksheet/threaded-comments.xlsx) | 人工注入线程批注并配对传统批注后重存 | 含 Excel 识别并重存的 `xl/threadedComments/threadedComment1.xml`（主线程、回复、`@Bob` `<mentions>`、`done="1"`）与 `xl/persons/person.xml`（含 Excel 自动生成的 `PeoplePicker` 提及人员条目）及配对 `tc={GUID}` `xl/comments1.xml` | [threaded-comments.md](../../../../docs/research/xlsx/threaded-comments.md) |

## 第三方生成（`third-party`）

目前没有第三方生成件。
