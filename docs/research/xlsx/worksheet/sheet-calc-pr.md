# 工作表计算属性与旧缓存

工作表未声明 `sheetCalcPr` 时，公式缓存也可能已经过期。Excel for Mac 在同一份旧缓存样张上读到 `sheetCalcPr fullCalcOnLoad="1"` 后，打开时更新了普通、共享和数组公式的结果，重存时省略了这个元素。

## 规范明确的结构与重算语义

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.79、§18.3.1.99 与 Strict、Transitional 两版 `sml.xsd` 对工作表计算属性的结构要求相同。

- `CT_Worksheet` 在必需的 `sheetData` 后、可选的 `sheetProtection` 前允许一个 `sheetCalcPr`，也可以省略。两版分别使用各自的 SpreadsheetML 主命名空间。
- `CT_SheetCalcPr` 无子元素。唯一属性 `fullCalcOnLoad` 可省略，默认值为 `false`，类型为 `xsd:boolean`。两版 XSD 均接受 `0`、`1`、`false`、`true` 及两端的 XML 空白，拒绝空串、大写 `TRUE`、`yes` 和以不换行空格开头的 `true`。
- §18.3.1.79 规定该标志表示因本表内容而请求在加载时完整计算工作簿，成功计算后应置为假。§18.2.2 另在工作簿 `calcPr` 上定义同名属性。§18.3.1.96 规定公式格的 `v` 保存上次计算的结果，见[公式与缓存值](formulas.md)。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

[公式母本](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)的 A1 至 A4 分别为 10、20、30、40。B1 为 `SUM(A1:A4)`，C1 是共享公式 `A1*2` 的主格，D1 是数组公式 `A1:A2+1` 的首格。

用 AppleScript 分别在两份副本中将 A1 改成 11 并保存。保持工作表的 `enable calculation` 为真时，B1 读数为 101，B1、C1、D1 的缓存依次为 101、22、12。先将其设为假再修改 A1 时，B1 仍读到 100，[原生旧缓存样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/stale-formula-cache.xlsx)中三个缓存依次为 100、20、11。两份文件均未写出 `sheetCalcPr`，工作簿都只声明 `<calcPr calcId="191029"/>`。

### 边界输入读取与重存

从旧缓存样张分别构造下列输入。只在 `xl/worksheets/sheet1.xml` 的 `sheetData` 后加入相应元素，保持其他内容不变。打开后工作表的 `enable calculation` 均为真。

| 工作表输入 | 打开后 B1 读数 | 重存后 B1、C1、D1 缓存 |
| --- | --- | --- |
| 省略元素 | 100 | 100、20、11 |
| `<sheetCalcPr/>` | 100 | 100、20、11 |
| `<sheetCalcPr fullCalcOnLoad="0"/>` | 100 | 100、20、11 |
| `<sheetCalcPr fullCalcOnLoad="1"/>` | 101 | 101、22、12 |

再取四份副本，分别设置两处 `fullCalcOnLoad`。打开后应用的 `calculation` 读数均为自动计算。

| 工作簿 `calcPr` | 工作表 `sheetCalcPr` | 打开后 B1 读数 | 重存后 B1、C1、D1 缓存 |
| --- | --- | --- | --- |
| `0` | `false` | 100 | 100、20、11 |
| `0` | `true` | 101 | 101、22、12 |
| `1` | `false` | 101 | 101、22、12 |
| `1` | `true` | 101 | 101、22、12 |

八份重存输出均省略 `sheetCalcPr`，工作簿的 `calcPr` 只保留 `calcId="191029"`。单看重存后的两个位置无法区分这些输入。

## openpyxl 3.1.3 实测

对第一组中 `fullCalcOnLoad="1"` 的输入调用 `load_workbook` 后另存，输出未保留 `sheetCalcPr`，B1、C1、D1 的 `v` 均为空。

## 未实测范围

未实测 Windows 和 Web 版 Excel、Strict 原生写出、手动计算模式、多工作表依赖及其他计算版本。上述工作表级重算声明均由合成输入提供。
