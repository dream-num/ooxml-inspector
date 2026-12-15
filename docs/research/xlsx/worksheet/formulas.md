# SpreadsheetML 公式与缓存值规范与 Excel 实测记录

本文档记录工作表单元格中 `<f>` 公式元素与缓存 `<v>` 载荷相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、`t="dataTable"` 模拟运算表公式、动态数组 `cm` + `xl/metadata.xml`（`XLDAPR`）扩展（留待独立专题验证）。

---

## 1. `<f>` 元素与公式类型（`ST_CellFormulaType`）

### 规范条款
- **ECMA-376 Part 1 §18.3.1.40（`f`）**：单元格公式存储在 `<c>` 的 `<f>` 子元素中，文本内容不含前导 `=`。常用属性包括：
  - `t`：公式类型，遵循 **§18.18.6 `ST_CellFormulaType`**，枚举为 `normal`（省略时默认值）、`shared`、`array`、`dataTable`；
  - `ref`：数组公式或共享公式主单元格覆盖的单元格区域（如 `C1:C4`）；
  - `si`：共享公式组索引（0-based 非负整数）。
- **缓存值 `<v>`**：公式单元格的 `<v>` 存储上次求值后的缓存结果；`<c>` 的 `t` 属性描述该缓存值的类型（数值省略 `t`、字符串用 `t="str"`、布尔用 `t="b"`、错误用 `t="e"`）。`<v>` 可省略（表示未缓存）。

---

## 2. Excel 实测（Mac Excel `16.115.3`）

### 2.1 Excel 原生写出（普通公式、各类型缓存、共享公式、数组公式）
在 `A1:A4` 写入 `10, 20, 30, 40`，并在 `B1:B4`、`C1:C4`、`D1:D2` 写入不同公式后原位保存，Excel 写出的 `sheet1.xml` 片段：

```xml
<sheetData>
  <row r="1" spans="1:4">
    <c r="A1"><v>10</v></c>
    <c r="B1"><f>SUM(A1:A4)</f><v>100</v></c>
    <c r="C1"><f t="shared" ref="C1:C4" si="0">A1*2</f><v>20</v></c>
    <c r="D1"><f t="array" ref="D1:D2">A1:A2+1</f><v>11</v></c>
  </row>
  <row r="2" spans="1:4">
    <c r="A2"><v>20</v></c>
    <c r="B2" t="str"><f>IF(A1&gt;5,"OK","NO")</f><v>OK</v></c>
    <c r="C2"><f t="shared" si="0"/><v>40</v></c>
    <c r="D2"><v>21</v></c>
  </row>
  <row r="3" spans="1:4">
    <c r="A3"><v>30</v></c>
    <c r="B3" t="str"><f>IF(A1&gt;5,"","NO")</f><v/></c>
    <c r="C3"><f t="shared" si="0"/><v>60</v></c>
  </row>
  <row r="4" spans="1:4">
    <c r="A4"><v>40</v></c>
    <c r="B4" t="b"><f>A1&gt;5</f><v>1</v></c>
    <c r="C4"><f t="shared" si="0"/><v>80</v></c>
  </row>
</sheetData>
```

观察到的关键事实：
- **普通公式省略 `t`**：`B1` 写出 `<f>SUM(A1:A4)</f>`，不含前导 `=`，数值缓存省略 `<c t>`。
- **字符串缓存走 `t="str"` 而非共享字符串**：`B2` 直接在 `<v>` 内写出 `OK`，不写入 `sharedStrings.xml`。
- **空字符串缓存写自闭合 `<v/>`**：`B3`（`=IF(A1>5,"","NO")`）写出 `t="str"` 与自闭合 `<v/>`，可与无 `<v>` 的未缓存公式严格区分。
- **共享公式主/从分工**：主格 `C1` 携带 `t="shared" ref="C1:C4" si="0"` 与公式文本 `A1*2`；从属格 `C2:C4` 仅写自闭合 `<f t="shared" si="0"/>`（无公式文本），但每格各自携带对应的缓存 `<v>`。
- **多格数组公式的非首格无 `<f>`**：`D1` 写出 `<f t="array" ref="D1:D2">A1:A2+1</f><v>11</v>`，区域内其余格 `D2` 仅写出 `<c r="D2"><v>21</v></c>`，本身不含 `<f>` 元素。

### 2.2 Excel 读取未缓存的共享公式
构造不含 `<v>` 缓存的共享公式样张：
```xml
<row r="1"><c r="A1"><v>7</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">A1*3</f></c></row>
<row r="2"><c r="A2"><v>8</v></c><c r="B2"><f t="shared" si="0"/></c></row>
```
Excel 无修复弹窗正常打开，对象模型读出 `B1 = 21`（`=A1*3`）、`B2 = 24`（`=A2*3`），确认无 `<v>` 的公式单元格与无文本的共享公式从属格均为标准合法写法。
