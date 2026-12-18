# 工作表合并计算的来源与标签

Excel for Mac 可以把同一来源同时记为名称和区域。按首列标签合并时，原生文件写出 `leftLabels="1"`，但本次三个含该属性的文件重开后，Excel 均未选中首列标签，重存时也移除了该属性。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.29–31、§18.3.1.99 及 Part 1、Part 4 的 `sml.xsd` 规定了以下结构。[工作簿](../workbook.md)列出了两套 SpreadsheetML 和关系命名空间。

- `CT_Worksheet` 中的 `dataConsolidate` 可省略，至多一次，位于 `sortState` 之后、`customSheetViews` 与 `mergeCells` 之前。
- `CT_DataConsolidate` 的 `function` 可省略，默认 `sum`。§18.18.17 的 11 个枚举见下文实测。`startLabels`、`topLabels` 和 `link` 均为可选布尔属性，默认值为假。§18.3.1.29 的属性表还列出 `xml:space`，两套 XSD 均未在该类型中声明它。
- Part 4 §15.3.1.3 为 Transitional 增加了与 `startLabels` 含义相同的 `leftLabels`，类型和默认值相同，Strict 没有此属性。[MS-OI29500 §2.1.612](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/387d2585-5753-451c-a29b-686ce0a01acc) 说明 Excel 使用 `leftLabels`。
- `dataConsolidate` 可包含一个 `dataRefs`。其 `count` 为可选的无符号 32 位整数，`dataRef` 子元素可以有零到多项。
- `CT_DataRef` 中四个属性均可省略，但 §18.3.1.30 要求使用 `name` 或同时使用 `sheet` 和 `ref`，两种写法互斥。`name` 和 `sheet` 为 `ST_Xstring`，`ref` 为 `ST_Ref`，`r:id` 用于外部工作簿。[MS-OI29500 §2.1.1090](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fe7f7a7d-5ec7-41f8-8631-3ac7884f0883) 规定区域可写为单格或从左上到右下的矩形。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[合并单元格样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/merged-cells.xlsx)的独立副本中，用 AppleScript 向 NoMerge 工作表的 D1:E3 和 G1:H3 分别写入两列数据。两块的标题均为 Region 和 Sales，第一块依次为 N、10 和 S、7，第二块为 S、13 和 N、6。在 Merges!F3 调用 `consolidate`，来源为这两块区域。

只改变汇总函数，均关闭标签和链接。`sum` 省略 `function`，其余十组分别写出 `average`、`count`、`countNums`、`max`、`min`、`product`、`stdDev`、`stdDevp`、`var` 和 `varp`。两条来源的 `sheet` 均为 `NoMerge`，`ref` 依次为 `D1:E3`、`G1:H3`，`count="2"`。

固定函数为平均值，单独启用首行或首列分别写出 `topLabels="1"` 或 `leftLabels="1"`。同时启用两项时，G4:G5 为 8 和 10。再开启创建链接，得到[带链接的合并计算](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/data-consolidate-links.xlsx)。对象模型 `consolidation options` 三项均为真，XML 同时声明两个标签属性和 `link="1"`。

在[定义名称样张](../../../../packages/xlsx/tests/fixtures/excel-native/workbook/defined-names.xlsx)的 Data!F3 以求和方式合并 `SalesTotal` 和 `Data!R2C1:R3C1`。两者指向同一区域，F3:F4 为 20 和 40。对象模型 `consolidation sources` 先返回区域再返回名称，[原生文件](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/data-consolidate-names.xlsx)同样先写 `<dataRef ref="A2:A3" sheet="Data"/>`，再写 `<dataRef name="SalesTotal"/>`。

### 边界输入读取与重存

在同一版本重开上述原生文件，读取对象模型后直接保存。下表中仅列出值为真的标签及链接选项。

| 原生平均值样张的选项 | 重开的对象模型 | 重存后的属性 |
| --- | --- | --- |
| 全关 | 全关 | 均省略 |
| 首行 | 首行 | `topLabels` |
| 首列 | 全关 | 均省略 |
| 首行、首列 | 首行 | `topLabels` |
| 首行、首列、创建链接 | 首行、创建链接 | `topLabels`、`link` |

**重存差异**。三组含首列标签的文件分别用原始副本和仅清理作者信息、工作簿路径的副本验证，两组实验均丢失 `leftLabels`。这五组的函数与来源保持不变。求和及混合名称与区域的两份样张重存后仍省略 `function`，来源未变。

## openpyxl 3.1.3 实测

用 `load_workbook` 读取带链接和混合名称与区域的两份原生样张，分别另存为 XLSX。两份输出的工作表 XML 都不再包含 `dataConsolidate`。

## 未实测范围

未实测 Windows、网页版、原生 Strict 输出、外部工作簿来源、显式默认值、空集合、计数失配或两个首列属性并存时的 Excel 行为。未在 Excel 中重存其余九种汇总函数。
