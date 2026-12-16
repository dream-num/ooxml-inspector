# 真 Excel 黄金样张清单

除明确标注的人工输入与第三方样张外，本目录收录由真实 **Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）** 生成并保存的最小公开 `.xlsx` 样张，用于回归验证 `@ooxml-inspector/xlsx` 对真实 Excel 产物的解析结果。

入库脱敏说明：将 `docProps/core.xml` 中的 `lastModifiedBy` 替换为 `fixture`（直接样式与行列交叉样张同时替换 `creator`），并移除 `xl/workbook.xml` 中的本机路径节点 `<x15ac:absPath>`；原生样张的工作表、共享字符串、样式与关系 Part 均与 Excel 原始保存字节完全一致。

| 文件名 | 实测内容与覆盖规则 | 对应研究档案 |
| --- | --- | --- |
| `workbook-sheets-excel.xlsx` | 含 `Summary`（`visible`）、`HiddenSheet`（`hidden`）、`VeryHiddenSheet`（`veryHidden`）与 `ChartTab`（`chartsheet`），验证 `<sheets>` 顺序、`chartsheet` 过滤、非连续 `sheetId`/`rId` 与 `date1904 = false` | [workbook.md](../../../../docs/research/xlsx/workbook.md) |
| `shared-strings-excel.xlsx` | 含重复共享字符串、前后空白（`xml:space="preserve"`）、换行文本与部分加粗富文本（首段省略 `<rPr>`） | [shared-strings.md](../../../../docs/research/xlsx/shared-strings.md) |
| `cells-excel.xlsx` | 含数值（省略 `t`）、布尔 `1`/`0`、普通字符串、字面量文本 `"#DIV/0!"`（`t="s"`）与真实错误公式 `=1/0` / `=NA()`（`t="e"`）以及仅加粗的空单元格（自闭合 `<c s="2"/>`） | [worksheet/cells.md](../../../../docs/research/xlsx/worksheet/cells.md) |
| `formulas-excel.xlsx` | 含普通数值公式、返回字符串的公式（`t="str"`）、返回空字符串的公式（`t="str"` + `<v/>`）、返回布尔的公式（`t="b"`）、共享公式主/从格（`C1:C4`）与多格数组公式（`D1:D2`） | [worksheet/formulas.md](../../../../docs/research/xlsx/worksheet/formulas.md) |
| `dimension-excel.xlsx` | 含空表（`A1`）、单格非 `A1`（`C4`）、稀疏多格（`B2:E7`）及合并与纯样式空单元格共同决定范围（`B2:F5`） | [worksheet/dimension.md](../../../../docs/research/xlsx/worksheet/dimension.md) |
| `merge-cells-excel.xlsx` | 含无合并工作表（省略 `<mergeCells>`）与横向（`A1:C1`）、纵向（`A3:A5`）、二维块（`C3:E5`）合并区域 | [worksheet/merge-cells.md](../../../../docs/research/xlsx/worksheet/merge-cells.md) |
| `cols-rows-excel.xlsx` | 含默认空白工作表与自定义列宽、合并相邻列（`B:C`）、隐藏列、AutoFit、列/行分组、整列/整行样式、自定义行高、隐藏行及不含单元格的空 `<row>` | [worksheet/sheet-format-pr.md](../../../../docs/research/xlsx/worksheet/sheet-format-pr.md)、[worksheet/cols.md](../../../../docs/research/xlsx/worksheet/cols.md)、[worksheet/rows.md](../../../../docs/research/xlsx/worksheet/rows.md) |
| [style-selection/](./style-selection/) | Mac Excel 原生 native，第三方 openpyxl、xlsxwriter，人工 values、sparse、merged、unmerged、adjacent、overlap、reverse、nested、equal、omit、zero、nostyles、noxfs。另含 merged、overlap、nostyles、noxfs 四份 Excel 重存件（文件名以 -resaved 结尾）和 318 条对象模型读数 | [坐标边界实验](../../../../docs/research/xlsx/styles/coordinate-boundaries.md) |
| [style-components/](./style-components/) | Excel 原生六种行列与单元格编辑顺序及 `report` 报表，基于 `CRX` 修改的 8 份组件对照和 3 份导入规则对照，附 143 条 Excel 读数 `readings.tsv`。原生件仅替换 creator、lastModifiedBy 并移除工作簿绝对路径。 | [组件组合及各输入改动](../../../../docs/research/xlsx/styles/component-combinations.md) |
| `styles-col-first-excel.xlsx`、`styles-row-first-excel.xlsx` | 原生工作簿，交换行列格式设置顺序，核对有值和无值交点的独立 XF | [交叉实测](../../../../docs/research/xlsx/styles/coordinate-excel.md) |
| `styles-coordinate-input.xlsx` | 人工输入。基于先列后行原件，仅修改工作表 XML，对照单元格是否存在、显式零、行标记与列默认 | [对照矩阵](../../../../docs/research/xlsx/styles/coordinate-excel.md) |
| `styles-coordinate-resaved-excel.xlsx` | 上述人工输入经 Mac Excel 重存。覆盖补写空单元格、去除行列声明和 XF 重新编号 | [重存与重开](../../../../docs/research/xlsx/styles/coordinate-excel.md) |
| `styles-direct-excel.xlsx` | 同一张表中的 B:C 列、第 4 行与 D1 共享 XF 1，B4 引用粗斜体 XF 2，E1 省略样式，F1 引用自定义数字格式。显式零索引副本由测试构造 | [styles/direct.md](../../../../docs/research/xlsx/styles/direct.md) |
| `styles-numfmts-excel.xlsx` | 含内建数字格式 `#,##0.00`（`numFmtId="4"`，省略于 `<numFmts>`）与 3 条自定义数字格式（`numFmtId` 176/177/178），验证 `<numFmts>` 解析与 `ST_Xstring` 格式串 | [styles/num-fmts.md](../../../../docs/research/xlsx/styles/num-fmts.md) |
| `styles-fonts-excel.xlsx` | 含 Arial 14pt 粗斜体红字、删除线、单/双/单双会计下划线、上标与下标及主题字体，验证 `<fonts>` 全属性与非固定子元素顺序 | [styles/fonts.md](../../../../docs/research/xlsx/styles/fonts.md) |
| `styles-fills-excel.xlsx` | 含保留项 `none`/`gray125`、主题色 + `tint` 填充、RGB 纯色填充、前景/背景双色 `gray125` 与 `lightTrellis` 图案填充 | [styles/fills.md](../../../../docs/research/xlsx/styles/fills.md) |
| `styles-borders-excel.xlsx` | 含默认空侧边 `<left/>`、四边混合线型与颜色（`mediumDashed`/`thick`/`thin`/`double`）、上/下/双对角线与 `indexed="64"` 系统色 | [styles/borders.md](../../../../docs/research/xlsx/styles/borders.md) |
| `styles-xfs-excel.xlsx` | 含居中顶对齐换行、缩进、缩小字体填充、45°/`-30°`（`120`）/竖排（`255`）文字旋转、解锁隐藏公式以及 42 条 `<cellStyleXfs>` 与本地化 `<cellStyles>` | [styles/xfs.md](../../../../docs/research/xlsx/styles/xfs.md) |
| `styles-dxfs-tables-excel.xlsx` | 含表格（`TableStyleMedium9`）与条件格式差量样式 `<dxf>`（`<b/>` + `<i val="0"/>` + 省略 `patternType` 的 `<bgColor>`）及 `<tableStyles>` 默认样式声明 | [styles/dxfs-table-styles.md](../../../../docs/research/xlsx/styles/dxfs-table-styles.md) |
| `defined-names-excel.xlsx` | 含工作簿级命名区域（`SalesTotal`）、隐藏常量（`HiddenConst`）与工作表级局部名称（`LocalRate`，`localSheetId="0"`） | [defined-names.md](../../../../docs/research/xlsx/defined-names.md) |
| `sheet-views-page-excel.xlsx` | 含红色标签页颜色、冻结首行首列窗格（`frozenSplit`）、隐藏网格线、125% 缩放、横向打印缩放与自定义页边距 | [worksheet/views-and-page.md](../../../../docs/research/xlsx/worksheet/views-and-page.md) |
| `links-filter-dv-excel.xlsx` | 含外部与工作簿内部超链接、AutoFilter 列筛选（`filterMode="1"`）及列表/整数区间数据验证（含输入提示与错误提示） | [worksheet/hyperlinks-dv-tables.md](../../../../docs/research/xlsx/worksheet/hyperlinks-dv-tables.md) |
| `comments-table-excel.xlsx` | 含 2 条单元格批注（含 `_x000D_` 换行，作者名已脱敏为 `fixture`）与带汇总行（`totalsRowCount="1"`、`totalsRowFunction="sum"`）的 `OrdersTable` 表格 | [table.md](../../../../docs/research/xlsx/table.md)、[comments.md](../../../../docs/research/xlsx/comments.md) |
| `sheet-protection-hf-excel.xlsx` | 含 SHA-512 工作表保护（`algorithmName`/`hashValue`/`saltValue`/`spinCount`、`formatCells="0"`）及页眉页脚（`<oddHeader>`/`<oddFooter>`） | [worksheet/protection-and-header-footer.md](../../../../docs/research/xlsx/worksheet/protection-and-header-footer.md) |
| `rich-text-excel.xlsx` | 含多段富文本 `<rPr>`（粗斜体、删除线、单/双下划线、上/下标、outline/shadow/extend、RGB 与主题色 `tint`）及东亚注音 `<rPh>` / `<phoneticPr>` | [shared-strings.md](../../../../docs/research/xlsx/shared-strings.md) |
| `sheet-extra-excel.xlsx` | 含 `<protectedRanges>`、顶层 `<sortState>`、顶层 `<phoneticPr>`、`<printOptions>`、`<rowBreaks>`/`<colBreaks>` 与 `<ignoredErrors>` | [worksheet/extra-blocks.md](../../../../docs/research/xlsx/worksheet/extra-blocks.md) |
| `workbook-protection-excel.xlsx` | 含 Excel 原生 SHA-512 `<workbookProtection>`（`lockStructure="1"`、`workbookAlgorithmName`/`workbookHashValue`/`workbookSaltValue`/`workbookSpinCount`）与 `<fileVersion>` | [workbook.md](../../../../docs/research/xlsx/workbook.md) |
| `metadata-dynarray-excel.xlsx` | 含 Excel 原生动态数组公式 `=SEQUENCE(3,1)` 产出的 `xl/metadata.xml`（`XLDAPR`、`futureMetadata`、`cellMetadata`、`cm="1"`）与 `xl/calcChain.xml` | [metadata.md](../../../../docs/research/xlsx/metadata.md)、[calc-chain.md](../../../../docs/research/xlsx/calc-chain.md) |
| `docprops-excel.xlsx` | 含 Excel 原生设置的 `docProps/core.xml`（`title`/`subject`/`creator`/`keywords`/`description`/`category`/`modified`）与 `docProps/app.xml`（`Application`/`Company`/`Manager`/`HeadingPairs`/`TitlesOfParts`/`AppVersion`） | [core-properties.md](../../../../docs/research/opc/core-properties.md)、[doc-props.md](../../../../docs/research/xlsx/doc-props.md) |
| `docprops-custom-excel.xlsx` | 含 Excel 打开并重存的 `docProps/custom.xml`（覆盖 `vt:lpwstr`/`vt:i4`/`vt:r8`/`vt:bool`/`vt:filetime` 与 `fmtid`/`pid`） | [doc-props.md](../../../../docs/research/xlsx/doc-props.md) |
| `external-links-excel.xlsx` | 含 Excel 原生外部工作簿引用（`workbook.xml` `<externalReferences>`、`xl/externalLinks/externalLink1.xml` 缓存 `<sheetNames>`/`<definedNames>`/`<sheetDataSet>` 与 `xxl21:alternateUrls`，外部绝对路径已脱敏为 `/fixture/extsource.xlsx`） | [external-links.md](../../../../docs/research/xlsx/external-links.md)、[workbook.md](../../../../docs/research/xlsx/workbook.md) |
| `chartsheet-excel.xlsx` | 含 Excel 原生图表工作表 `ChartTab`（`xl/chartsheets/sheet1.xml`，含 `<sheetViews>`、`<pageMargins>`、`<pageSetup orientation="landscape" blackAndWhite="1" draft="1"/>`、`<headerFooter>` 与 `<drawing>`） | [chartsheet.md](../../../../docs/research/xlsx/chartsheet.md) |
| `threaded-comments-excel.xlsx` | 含 Excel 识别并重存的 `xl/threadedComments/threadedComment1.xml`（主线程、回复、`@Bob` `<mentions>`、`done="1"`）与 `xl/persons/person.xml`（含 Excel 自动生成的 `PeoplePicker` 提及人员条目）及配对 `tc={GUID}` `xl/comments1.xml` | [threaded-comments.md](../../../../docs/research/xlsx/threaded-comments.md) |
| `drawing-excel.xlsx` | 含 Excel 原生/重存的工作表绘图 `xl/drawings/drawing1.xml`（矩形形状 `<xdr:sp>` 与 `<xdr:txBody>`、嵌入式图表 `<xdr:graphicFrame>`、嵌入式 PNG 图片 `<xdr:pic>` 与 `xl/media/image1.png`） | [drawing.md](../../../../docs/research/xlsx/drawing.md) |
| `charts-excel.xlsx` | 含 4 个真 Excel 图表 Part（`chart1..4.xml`：簇状柱形图含标题/底部图例/系列数据标签、带标记折线图、饼图与 XY 散点图） | [chart.md](../../../../docs/research/drawingml/chart.md) |
