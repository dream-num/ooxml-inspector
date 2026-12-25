# 工作簿与工作表中的透视表引用、定义与报表区域

工作簿通过 `x15:pivotTableReferences` 显式引用非工作表透视表，工作表通过隐式关系引用透视表。同一工作表的多张透视表可以共用缓存，各自的 `location` 声明报表区域。在带报表筛选的样张中，Excel 将筛选值写在 B7，而 `location@ref` 为 A9:B11。

## 规范

以下条款来自 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1。Part 1 Strict 与 Part 4 Transitional 的 `sml.xsd` 对下列元素的基数和属性类型要求一致。两套命名空间见[工作簿](workbook.md)。

- §12.3.11 规定工作表通过隐式 `pivotTable` 关系指向包内的透视表定义。透视表与缓存的关系见[透视缓存引用](pivot-caches.md)。
- §18.10.1.73 和附录 A.2 的 `CT_pivotTableDefinition` 要求根元素有 `name`、`dataCaption`（均为 `ST_Xstring`）及 `cacheId`（`unsignedInt`）。`location` 必须且只出现一次，排在所有可选区块之前。其后的字段、行列、格式、筛选等区块各至多出现一次，`extLst` 排在最后。
- §18.10.1.49 和 `CT_Location` 要求 `ref`（`ST_Ref`）及三个相对左上角的偏移量 `firstHeaderRow`、`firstDataRow`、`firstDataCol`。正文将 `ref` 描述为首行，但该节示例给出多行区域 B6:G13，实测也写出多行区域。
- 筛选区行列数 `rowPageCount` 和 `colPageCount` 可省略。它们与三个偏移量均为 `unsignedInt`。正文描述筛选字段默认排成一列，每个字段占一行。XSD 给两个计数属性的默认值均为 0。

- §18.10.1.69、§18.10.1.45、§18.10.1.29 区分字段、字段成员与轴上的字段引用。`item@x` 为无符号整数，`field@x` 为有符号整数。对于非 OLAP 表，行列字段的轴声明对应 `rowFields`、`colFields` 中的索引，报表筛选和值字段对应 `pageFields`、`dataFields` 中的 `fld`。参见 [MS-OI29500 §2.1.783](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/991b9d72-7f54-4454-ac78-01c6f4e5249b)。
- §18.10.1.44、§18.10.1.17、§18.10.1.84 及 `CT_I`、`CT_X` 允许行列项目 `i` 含零个或多个 `x`。每个 `x` 的 `v` 为可选的有符号整数，默认值为 0。
- §18.10.1.62 的 `pageField` 使用有符号的 `fld`、`hier` 和无符号的 `item`。§18.10.1.22 的 `dataField` 要求无符号的 `fld`，`subtotal` 默认 `sum`，`showDataAs` 默认 `normal`。§18.10.1.74 的 `pivotTableStyleInfo` 保存样式名称及行列显示开关。
- 附录 A.2 中的字段集合、成员集合及行列项目集合都允许省略 `count`（`unsignedInt`），容器一旦出现，至少要有一个对应子元素。`CT_PivotField` 中的 `items`、`autoSortScope` 和 `extLst` 各自可省略，按此顺序出现。§18.10.1.1 定义自动排序范围，`CT_AutoSortScope` 要求其中恰有一个 `pivotArea`。`CT_PageField`、`CT_DataField` 各允许末尾的 `extLst`。
- `CT_pivotTableDefinition` 的 `dataOnRows` 默认为 false，`dataPosition` 为可选的无符号整数。版本号为 `unsignedByte`，`AG_AutoFormat` 包含一个无符号整数和六个布尔属性。`CT_PivotTableStyle` 的名称为普通字符串。

### 工作簿级透视表引用

[MS-XLSX §2.2.4.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e29966e2-5baa-4fcf-84c9-082025e1be13) 将工作簿 `extLst/ext` 的 URI `{983426D0-5260-488c-9760-48F4B6AC55F4}` 对应到 `pivotTableReferences`。容器及其子元素的命名空间均为 `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main`。

- [§2.4.40](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d9ac8a39-60a6-4939-89cc-8d9de42e4b48) 和 [§2.6.86](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/03139118-595a-4582-8d16-b8a292cb5528) 规定 `pivotTableReferences` 的类型为 `CT_PivotTableReferences`。XSD 要求按序包含至少一个 `pivotTableReference`，数量上限为 `unbounded`，正文另要求少于 2³¹ 项。
- [§2.6.87](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b367a159-fe7e-4213-9382-b57fc7566a49) 的 `CT_PivotTableReference` 无元素或文本内容，必填属性 `r:id` 指向工作簿到透视表定义的关系。正文要求目标为非工作表透视表，`location/@ref` 以 `A1` 开头，名称在工作簿内唯一，且 [x15 透视缓存](pivot-caches.md#工作簿扩展)中有相同的 `cacheId`。规范未说明 Excel 如何处理将普通工作表透视表移至此处的输入。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

按[原生制样](pivot-caches.md#原生制样)第 1 至 3 步生成[三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)。Sales 的关系文件依次指向 `pivotTable3.xml`、`pivotTable2.xml` 和 `pivotTable1.xml`。三张表的区域依次为 A9:B13、E9:F13 和 I9:J12，缓存 ID 为 0、0 和 4。三个偏移量均为 1，三张表均省略筛选区行列数。

另取第 1 步的单表副本，用 AppleScript 将 Product 的方向设为页字段并将当前页设为 Tea，保存为[筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-page.xlsx)。Excel 对象模型读出 B7 为 Tea，B11 合计 10。文件中 `ref="A9:B11"`，三个偏移量和两个筛选区计数均为 1。样张已移除本机路径，并将作者、最后修改者和缓存中的 `refreshedBy` 替换为 `fixture`。

Sales 工作表的 A1:C5 包含 Region、Product、Amount，按 Region 求和得 B13 = 26。每项实验在独立副本上运行。用 AppleScript 引用目标工作簿中的第一张透视表，操作后记录行、列、报表筛选、值字段数，读取 A7:D15 和第一个值字段的汇总函数，再保存、关闭。

```applescript
tell application "Microsoft Excel"
    set sh to worksheet "Sales" of targetBook
    set pt to pivot table 1 of sh
    -- 列字段与平均值样张
    set pivot field orientation of pivot field "Product" of pt to orient as column field
    set function of data field 1 of pt to do average
    log {get count of row fields of pt, get count of column fields of pt, get count of page fields of pt, get count of data fields of pt}
    log (get value of range "A7:D15" of sh)
    log (get function of data field 1 of pt)
end tell
```

| 操作与文件 | Excel 读数及保存后的透视表定义 |
| --- | --- |
| [Product 放到列，Amount 求平均](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-column.xlsx) | D14 = 6.5。区域 A9:D14，首数据行、列偏移分别为 2、1。行列字段的 x 分别为 0、1。值字段 fld 为 2，subtotal 为 average |
| [Product 放到报表筛选区，current page 设为 Tea](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-page.xlsx) | B7 为 Tea，B11 = 10。区域 A9:B11 不含筛选区。rowPageCount、colPageCount 均为 1。pageField 的 fld、item、hier 分别为 1、1、−1。Product 的成员依次为 x=1、x=0 和默认项 |
| Product 作为第二个行字段 | rowFields 依次为 0、1。rowItems 有 7 项，含 `<i r="1"><x v="1"/></i>` |
| 再将 Amount 设为值字段 | dataFields 的两项均指向 fld=2。colFields 中出现 `<field x="-2"/>` |
| [在双值副本上将第二项设为总计百分比](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-percent.xlsx) | C10 约为 10/26，C13 = 1。第二项写出 showDataAs="percentOfTotal"、numFmtId="10"。dataOnRows 省略 |
| [在另一双值副本上将值移到行](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-onrows.xlsx) | 区域 A9:B20。dataOnRows="1"，rowFields 依次为 0、−2。rowItems 有 11 项，第三项是 `<i r="1" i="1"><x v="1"/></i>` |

双值副本由 `set pivot field orientation of pivot field "Amount" of pt to orient as data field` 得到。在各自副本上分别执行 `set calculation of data field 2 of pt to pivot field calculation percent of total` 和 `set pivot field orientation of data pivot field of pt to orient as row field`。

### 自动排序范围

在[双值百分比样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-percent.xlsx)的两个副本中，用 AppleScript 对第一张透视表的 Region 行字段执行 `auto sort`，分别指定以下排序字段。两份文件都写出 `sortType="descending"`。

| 排序字段 | 第一个 `pivotField` 的写出结果 |
| --- | --- |
| [Region 标签](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-sort-label.xlsx) | 无 `autoSortScope` |
| [第二个值字段“求和项:Amount2”](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-sort-value.xlsx) | `autoSortScope/pivotArea` 写出 `dataOnly="0"`、`outline="0"` 和 `fieldPosition="0"`。唯一的 `reference` 写出 `field="4294967294"`、`count="1"`、`selected="0"`，内含 `<x v="1"/>` |

重新打开脱敏副本，`auto sort order` 均为降序，`auto sort field` 分别为 Region 和求和项:Amount2。重存后两份透视表定义各自仅改变了 `cacheId`。

### 边界输入读取与重存

重新打开筛选样张，Excel 对象模型读得一个行字段、一个页字段和一个数据字段。重存前后 `location` 的六个属性相同，`cacheId` 从 39 变为 46。

1. 用 Excel 分别打开并重存“原生写出”一节表中带链接的四个样张、双行字段样张和一份合成输入。合成输入只将列字段样张第一个行项目的 `<x/>` 改为 `<x v="0"/>`。六组的 cacheId 都改变了，且各自仍与工作簿声明一致。按元素顺序比较透视表定义的标签、属性和文本，除 cacheId 外仅合成输入的显式零被省略。
2. 用 openpyxl 3.1.3 的 `load_workbook` 和 `save` 分别重存这四份文件。用 Excel 再打开，四种字段的数量、A7:D15 读数及第一个值字段的汇总函数都与对应原件一致。该范围只覆盖行布局样张的一部分。
3. openpyxl 对原先省略的汇总和显示方式写出 `sum` 和 `normal`，Excel 再保存时又省略这些默认值。四份文件的透视表根节点原有两个扩展，openpyxl 重存后为零，Excel 再重存后只有一个。读数一致仍伴有扩展丢失。
4. 未入库第三方透视表工作簿样本中的 `<location ref="$A$3:$I$9"/>` 在同版本 Excel for Mac 中**无修复弹窗打开**，透视表保持完整，重存后规范化为 `<location ref="A3:I9" .../>`。

## Excel for Mac 16.118.1（16.118.26121929）实测

### 将工作表透视表移至工作簿后重存

在[原生透视图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/pivot-chart-formats.xlsx)的副本中，将 `xl/worksheets/_rels/sheet1.xml.rels` 指向 `../pivotTables/pivotTable2.xml` 的 `pivotTable` 关系移到 `xl/_rels/workbook.xml.rels`，改为 `Id="rId99"`、`Target="pivotTables/pivotTable2.xml"`。在 `xl/workbook.xml` 的 `extLst` 末尾追加上述 URI 的扩展，内容为 `<x15:pivotTableReferences><x15:pivotTableReference r:id="rId99"/></x15:pivotTableReferences>`。目标仍是使用标准缓存 346 的普通工作表透视表。

Excel 打开时没有修复提示。重存后，工作簿中的该扩展与 `rId99` 关系均消失，工作表仍保留另外两张透视表。此结果仅覆盖上述合成输入。

## 未实测范围

Windows 版 Excel、网页版 Excel、Strict 工作簿原生写出、多个报表筛选字段和 OLAP 透视表均未实测。原生数据模型或 OLAP 透视图所用的非工作表透视表重存行为，以及空 `<x15:pivotTableReferences/>`、缺少或悬空的 `r:id` 是否触发 Excel 修复，均未实测。
