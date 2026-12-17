# 工作表中的透视表定义与报表区域

同一工作表的多张透视表可以共用缓存，各自的 `location` 声明报表区域。在带报表筛选的样张中，Excel 将筛选值写在 B7，而 `location@ref` 为 A9:B11。

## 规范

以下条款来自 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1。Part 1 Strict 与 Part 4 Transitional 的 `sml.xsd` 对下列元素的基数和属性类型要求一致。两套命名空间见[工作簿](workbook.md)。

- §12.3.11 规定工作表通过隐式 `pivotTable` 关系指向包内的透视表定义。透视表与缓存的关系见[透视缓存引用](pivot-caches.md)。
- §18.10.1.73 和附录 A.2 的 `CT_pivotTableDefinition` 要求根元素有 `name`、`dataCaption`（均为 `ST_Xstring`）及 `cacheId`（`unsignedInt`）。`location` 必须且只出现一次，排在所有可选区块之前。其后的字段、行列、格式、筛选等区块各至多出现一次，`extLst` 排在最后。
- §18.10.1.49 和 `CT_Location` 要求 `ref`（`ST_Ref`）及三个相对左上角的偏移量 `firstHeaderRow`、`firstDataRow`、`firstDataCol`。正文将 `ref` 描述为首行，但该节示例给出多行区域 B6:G13，实测也写出多行区域。
- 筛选区行列数 `rowPageCount` 和 `colPageCount` 可省略。它们与三个偏移量均为 `unsignedInt`。正文描述筛选字段默认排成一列，每个字段占一行。XSD 给两个计数属性的默认值均为 0。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

按[原生制样](pivot-caches.md#原生制样)第 1 至 3 步生成[三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)。Sales 的关系文件依次指向 `pivotTable3.xml`、`pivotTable2.xml` 和 `pivotTable1.xml`。三张表的区域依次为 A9:B13、E9:F13 和 I9:J12，缓存 ID 为 0、0 和 4。三个偏移量均为 1，三张表均省略筛选区行列数。

另取第 1 步的单表副本，用 AppleScript 将 Product 的方向设为页字段并将当前页设为 Tea，保存为[筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-page.xlsx)。Excel 对象模型读出 B7 为 Tea，B11 合计 10。文件中 `ref="A9:B11"`，三个偏移量和两个筛选区计数均为 1。样张已移除本机路径，并将作者、最后修改者和缓存中的 `refreshedBy` 替换为 `fixture`。

### 边界输入读取与重存

重新打开筛选样张，Excel 对象模型读得一个行字段、一个页字段和一个数据字段。重存前后 `location` 的六个属性相同，`cacheId` 从 39 变为 46。

## 未实测范围

Windows、网页版 Excel、Strict 原生写出、多个报表筛选字段和 OLAP 透视表均未实测。
