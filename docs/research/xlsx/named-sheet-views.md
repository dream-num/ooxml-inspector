# 命名工作表视图

命名工作表视图通过工作表关系单独存放。视图可包含多组筛选和排序，列筛选允许只列出列号。

## 规范

### 部件与作用域

[MS-XLSX §2.1.19](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4b4d6448-d997-4ebe-9153-5c2c67d16972) 定义工作表的隐式关系 `http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView`，目标的内容类型为 `application/vnd.ms-excel.namedsheetviews+xml`。根 `namedSheetViews` 属于 `http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews`。正文称部件存在即表示至少有一个视图，[§2.6.211](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/16f83526-7117-4942-869d-ad31f86b937d) 和 [§5.26](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/55396aef-0c07-4ffb-9ffb-e48b6d339abe) 的 XSD 则允许零个。

[§2.6.210](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/55eac87a-38a0-42d4-bbc9-2e339312d2d2) 要求每个视图有唯一名称和标识。正文限制名称为 1–127 个字符，禁止分号和首尾空白，保留 `_xlnsv.` 前缀。XSD 只要求 `xsd:string`。标识按 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §22.9.2.4 的 `ST_Guid` 声明，带花括号，十六进制字母大写。

### 筛选与排序

- [§2.6.212](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e132d9cc-c711-4fb3-aa28-e7356a791b1c) 的 `nsvFilter` 指向一个自动筛选，要求提供 `filterId`，允许省略 `ref`、`tableId`。工作表自身的自动筛选建议写 `tableId="0"`。
- [§2.6.209](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/156596a9-2bb5-4351-bcd0-39889d4fa26f) 允许一个 `columnFilter` 包含零或多个 `filter`。其内容类型是 SpreadsheetML 的 `CT_FilterColumn`。有颜色筛选时须附内联 `dxf`，否则须省略。
- [§2.6.214](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/058dbac6-0b8b-45f4-af04-555c14470870) 限定每组 0–64 条排序规则。[§2.6.213](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cd611e3d-7b67-404d-8934-bd2b6e738c75) 允许每条规则省略条件，或在普通与富值条件间二选一。正文明确将内联 `dxf` 与 `sortCondition` 的 `dxfId` 配对，未明确规定 `richSortCondition` 的配对要求。
- [§2.6.61](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/af08b870-9b06-4812-a4d6-7bc80d819e62) 与 [§2.6.169](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/984b10b8-77a0-4273-88af-df98616ee8e1) 要求列出排序范围。颜色排序可带格式标识，图标排序可带图标集与序号。正文按图标集大小限制序号，限制富值键长度不超过 255 个字符。XSD 分别使用 `unsignedInt` 和 `ST_Xstring`。

§5.26 中各包装元素属于命名视图命名空间。内嵌的筛选、差异格式与扩展列表使用 SpreadsheetML 类型，Strict 和 Transitional 的主命名空间分别为 `http://purl.oclc.org/ooxml/spreadsheetml/main` 与 `http://schemas.openxmlformats.org/spreadsheetml/2006/main`。两版 ECMA-376 均未单独定义命名视图。排序组选项默认 `sortMethod="none"`、`caseSensitive="false"`，条件默认 `sortBy="value"`、`descending="false"`、`iconSet="3Arrows"`。

§5.26 的 `CT_ColumnFilter` 和 `CT_SortRule` 分别允许零或一个 `dxf`，未要求它与颜色筛选或格式编号配对。普通与富值排序条件的 XSD也未按 `sortBy` 限定 `dxfId`、`iconSet`、`iconId` 是否出现。

## 未实测范围

[工作表筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/filter-and-sort.xlsx) 的第一张表已有 `D1:E4` 自动筛选，没有命名视图关系。在副本中添加命名视图只构成组合样例。未取得带此部件的原生工作簿。颜色筛选或带 `dxfId` 的排序缺少内联格式、仅有内联格式、非颜色排序带 `dxfId`、非图标排序带 `iconSet` 或 `iconId` 的打开提示和重存结果均未实测。Excel for Mac 16.115.3（16.115.26112915）在锁屏期间未能通过自动化确认副本打开。原生写出、重存、Strict 文件、空视图集合和超出正文限制时的处理均未实测。
