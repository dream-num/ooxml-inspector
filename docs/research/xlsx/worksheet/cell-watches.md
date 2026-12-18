# 工作表监视窗口的单格引用

监视窗口可以记录使用范围外的空白格。Excel for Mac 重存时保留了这样的引用，将小写列名转为大写，并合并了同一地址的重复项。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.8、§18.3.1.9、§18.3.1.99 和 §18.18.7 明确了以下约束。

- Strict 和 Transitional 两版 `sml.xsd` 分别使用各自的 SpreadsheetML 主命名空间。`CT_Worksheet` 在 `customProperties` 和 `ignoredErrors` 之间允许一个可省略的 `cellWatches`。
- 容器一旦出现，须包含至少一个 `cellWatch`。每项没有子元素，必填属性 `r` 指向本表的单个单元格。两版 XSD 都将 `ST_CellRef` 限制为字符串，单靠 XSD 验证不能排除空串或区域引用。
- [MS-OI29500 §2.1.1079](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/044c2ba4-098b-4b15-b960-3f7f972665df) 说明 Excel 单格引用使用大写列名 A 至 XFD 和行号 1 至 1048576。上述 ECMA 条款未要求监视项互异，也未要求目标在 `sheetData` 中存在。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[公式母本](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)的副本中，分别对 D1、B1、E7 调用 VBA [Watches.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.watches.add)。`Application.Watches.Count` 从 0 变为 3。遍历集合读取 `Source.Address` 时报运行时错误 1004，以下地址来自[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-watches.xlsx)的工作表 XML。

```xml
<cellWatches>
  <cellWatch r="D1"/>
  <cellWatch r="B1"/>
  <cellWatch r="E7"/>
</cellWatches>
```

D1 是数组公式首格，B1 是普通公式。E7 没有对应的 `c` 元素，`dimension` 仍为 `A1:D4`。脱敏后重新打开并保存，工作表 XML 字节不变。

### 边界输入读取与重存

在原生样张中替换第一项，或在公式母本的 `pageMargins` 后插入监视列表。下表依次列出各项的 `r`。四份合成输入重存后均保留 `<dimension ref="A1:D4"/>`，均未新增 E7 的单元格记录。

| 合成输入 | 重存输出 |
| --- | --- |
| B1、D1、E7 | B1、D1、E7 |
| D1、B1、D1、E7 | D1、B1、E7 |
| d1、B1、E7 | D1、B1、E7 |
| XFD1048576、B1、E7 | XFD1048576、B1、E7 |

小写输入超出 MS-OI29500 描述的形式，本次 Excel 可以读取，写出时改为大写。

## openpyxl 3.1.3 实测

对 B1、D1、E7 的 Excel 重存件调用 `load_workbook` 后另存，工作表 XML 中不再包含 `cellWatches`。

## 未实测范围

未实测 Windows 和 Web 版 Excel、Strict 原生写出、多工作表监视窗口显示、越界行列及非法地址的修复行为。
