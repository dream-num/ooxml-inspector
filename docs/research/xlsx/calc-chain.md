# 计算链（`xl/calcChain.xml`）

`xl/calcChain.xml` 记录工作簿中公式单元格的求值顺序与依赖层级，无公式的工作簿通常省略该 Part。Excel for Mac 原生写出时为数组公式与新依赖层级分别标记 `a="1"` 与 `l="1"`，且打开时校验计算链与工作表公式的一致性，残留指向非公式单元格的 `<c>` 记录会触发内容修复提示。

## 规范

依据 ECMA-376 Part 1 §12.3.1 与 §18.6：

- **Part 定位（§12.3.1）**：通过 `workbook.xml.rels` 中的 `calcChain` 关系定位（Transitional 与 Strict 均支持），工作簿最多包含 1 个计算链 Part；无公式的工作簿通常省略。
- **根元素 `<calcChain>`（§18.6.2）**：按序包含 1..unbounded 个 `<c>` 与可选 0..1 个 `<extLst>`。
- **条目 `<c>`（`CT_CalcCell`，§18.6.1）**：
  - `r`（`ST_CellRef`）：Strict 中必填，Transitional 中可选（Transitional 另含旧式兼容属性 `ref`，Strict 已移除）；
  - `i`（`xsd:int`，可选，默认 `0`）：工作表 `sheetId`，规范语义中省略时沿用前一条 `<c>` 的 `i`；
  - `s` / `l` / `t` / `a`（均为可选 `xsd:boolean`，默认 `false`）：分别表示子计算链、新依赖层级、新线程、数组公式标记。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在 4 份原生样张中观察到的 `xl/calcChain.xml`：

- [公式样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)：含 11 条 `<c>` 记录，数组公式单元格携带 `a="1"`，新依赖层级携带 `l="1"`，如 `<c r="D1" i="1" l="1" a="1"/><c r="C1" i="1"/>...<c r="D2" i="1"/>`；
- [动态数组元数据样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/dynamic-array-metadata.xlsx)：动态数组公式 `=SEQUENCE(3,1)` 写出单条 `<c r="C1" i="1" l="1" a="1"/>`；
- [单元格值样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx)：写出 `<c r="G1" i="1" l="1"/><c r="F1" i="1"/>`；
- [批注与表格汇总样张](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)：汇总行公式写出 `<c r="B4" i="1" l="1"/>`。

### 边界输入读取与重存

- **与工作表公式一致性**：当 `xl/calcChain.xml` 中残留指向非公式单元格的 `<c>` 记录时，Excel 打开工作簿会弹出内容修复提示。

## 未实测范围

Windows Excel、Excel for the Web、省略 `i` 沿用前项 `sheetId` 的多工作表计算链写出、旧式 Transitional `ref` 别名属性、`s`/`t` 标志在 Excel 中的触发条件，以及上述修复提示后的重存输出细节均未实测。
