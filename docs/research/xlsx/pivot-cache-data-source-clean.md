# 透视缓存的同步声明（`dataSourceClean`）

Excel for Mac 修改源单元格后，保存时去掉了对应缓存的 `dataSourceClean`。重新打开再保存，标记恢复为 `1`，但缓存记录仍是旧值。仅凭这项声明无法证明保存时缓存与源数据实际一致。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.67、§18.2.7、§18.2.10 和 Part 1、Part 4 的 `sml.xsd` 规定，[缓存定义](./pivot-cache-definition.md)末尾可有一个 `extLst`，其中可包含零到多个 `ext`。Strict 和 Transitional 的 `CT_Extension` 均要求一个子元素。正文以 `uri` 标识扩展，XSD 将该属性声明为可选的 `xsd:token`。

[MS-XLSX §2.4.116](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/dfceda99-a276-4c85-8fed-c800c587c500) 将 `dataSourceClean` 定义为保存文件时是否已知缓存与源数据同步的声明，并要求元素出现时值必须为真。[§5.46](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6b811658-ed20-43d5-b6f7-7f3f21a43fb4) 在 `http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean` 中声明该元素，类型是 `xsd:boolean`，默认值为 `false`。按 [XML Schema Part 2 §3.2.2](https://www.w3.org/TR/xmlschema-2/#boolean)，真值可以写成 `1` 或 `true`。空元素按 XSD 取默认值后不满足正文的真值要求。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

用 AppleScript 分别操作[两份缓存的工作簿](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)的独立副本。工作表 `Sales` 的两块源区域为 `A1:C5` 和 `E1:F4`。将各缓存定义的 `worksheetSource/@ref` 与经关系定位的[缓存记录](./pivot-cache-records.md)配对。两份定义中同步标记的扩展 URI 均为 `{F4336242-56EE-4DD3-A5F7-E900642BF6E9}`，子元素为 `xlpdsc:dataSourceClean`。此 URI 来自样张。

下表对照第一块源区域。首条记录中的金额来自 C2，B13 为透视表合计。

| 操作 | C2 | 首条记录金额 | B13 | 同步标记 |
| --- | ---: | ---: | ---: | --- |
| 直接保存 | 7 | 7 | 26 | `1` |
| [修改 C2 后保存](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-edited.xlsx) | 77 | 7 | 26 | 省略 |
| [重开修改件，再保存](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-reopened.xlsx) | 77 | 7 | 26 | `1` |
| [修改 C2 后全部刷新再保存](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-refreshed.xlsx) | 77 | 77 | 96 | `1` |

全部刷新时，先读到 B13 为 96 再保存。刷新件中 `A1:C5` 对应的定义文件从 `pivotCacheDefinition1.xml` 变为 `pivotCacheDefinition2.xml`。以上四组中，第二块源区域对应的标记始终为 `1`，首条记录的数量为 5。

### 边界输入读取与重存

在另一份副本上仅把第二块源区域的 F2 从 5 改为 55。保存后只有第二份缓存的标记消失。重开再保存后，这份缓存的标记也恢复为 `1`，F2 仍为 55，首条记录仍为 5，透视表合计 J12 仍为 11。

对两组修改后未刷新的文件，分别从 Excel 原生输出和脱敏副本重开再保存，均复现标记恢复、记录未更新的结果。对照件和全部刷新件重存后，标记、首条记录和合计均保持不变。

在重开修改件的独立副本中，只改 `xl/pivotCache/pivotCacheDefinition1.xml` 中的 `xlpdsc:dataSourceClean`。对照值 `1`、显式的 `0`、`false` 和空元素均能直接打开，重存后都写成 `1`。Excel 接受了正文未允许的输入，重存结果无法区分原声明。

## 未实测范围

Windows 版 Excel、Excel 网页版、Strict 原生写出、外部数据源以及 Excel 对非布尔文本或含子元素的输入的处理均未实测。
