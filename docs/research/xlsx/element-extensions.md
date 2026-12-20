# SpreadsheetML 子元素的扩展列表

同一份工作表可以在行、单元格、条件格式和规则等不同层级声明 `extLst`。扩展所属的元素由它在 XML 中的位置确定。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.2.7、§18.2.10 与 Part 1、Part 4 的 `sml.xsd` 定义了通用扩展列表。以下元素均允许在子元素序列末尾声明至多一个 `extLst`。Strict 和 Transitional 的基数与相对位置相同，使用各自的 [SpreadsheetML 命名空间](workbook.md)。

| 宿主元素 | Part 1 条款 | `extLst` 之前允许的直接子元素 |
| --- | --- | --- |
| `workbookView`、图表工作表 `sheetView` | §18.2.30、§18.3.1.86 | 无 |
| 工作表 `sheetView` | §18.3.1.87 | `pane`、`selection`、`pivotSelection` |
| `row`、`c` | §18.3.1.73、§18.3.1.4 | 行内为 `c`，单元格内为 `f`、`v`、`is` |
| `conditionalFormatting`、`cfvo` | §18.3.1.18、§18.3.1.11 | 前者为 `cfRule`，后者无 |
| `tableColumn`、`xmlColumnPr` | §18.5.1.3、§18.5.1.7 | 前者为列公式、汇总公式和 `xmlColumnPr`，后者无 |
| `xf`、`dxf` | §18.8.45、§18.8.14 | 前者为对齐和保护，后者为字体、数字格式、填充、对齐、边框和保护 |

`CT_ExtensionList` 允许零到多个 `ext`。`CT_Extension` 的 `uri` 是可选的 `xsd:token`，载荷为一个按 `lax` 处理的 `xsd:any` 子元素。另见[命名样式扩展的重存结果](styles/named-style-identifiers.md#边界输入读取与重存)与[内联差量格式的命名空间](worksheet/x14-differential-formats.md#规范)。

## Excel for Mac 16.115.3（16.115.26112915）样张核对

### 原生写出

[条件格式与表格样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)的首行有两个共享字符串单元格，B2 的值为 5。工作簿视图、工作表视图、行、单元格、标准条件格式、表列、`xf` 和 `dxf` 均未带各自的 `extLst`。样式表根级的扩展另见[样式表原生写出](styles/overview.md#原生写出)。

### 合成输入

在上述样张的 `xl/worksheets/sheet1.xml` 中，分别在首个 `</c>` 和首个 `</row>` 前插入下列结构。单元格用 `cell`，行用 `row`。

```xml
<extLst><ext uri="urn:cell"><p:flag xmlns:p="urn:fixture" host="cell"/></ext></extLst>
```

## 未实测范围

本机 Excel 有其他工作簿的模态窗口，无法完成合成输入的打开和重存。未实测上述各位置的自定义载荷是否保留，也未实测乱序或重复声明的恢复行为、Strict 原生写出、Windows 及网页版 Excel。
