# 工作表单元格与数据类型（`<sheetData>` / `<c>`）

`<c>` 的 `t` 属性省略时默认为数值（`n`），Excel 原生写出数值省略 `t`、布尔写 `1`/`0`、字面量错误文本走 `t="s"` 而真实错误值走 `t="e"`，仅带样式的空单元格写为自闭合 `<c r="..." s="..."/>`。读取边界输入时，Excel 支持 `inlineStr`（排除 `<rPh>` 注音）、`t="b"`、`t="e"`、`t="d"`（按 1900 序列号解析）以及无 `<v>` 的 `<c t="n"/>`。

## 规范

- **ECMA-376 Part 1 §18.3.1.80（`sheetData`）与 §18.3.1.73（`row`）**：`<sheetData>` 稀疏存储工作表中有内容或样式的行 `<row>`；`r` 为 1-based 行号。
- **ECMA-376 Part 1 §18.3.1.4（`c`）**：
  - `r`：1-based A1 单元格坐标（如 `A1`、`AA10`）；
  - `s`：样式索引，对应 `styles.xml` 中 `<cellXfs>` 的 0-based 下标（省略时为默认样式 `0`）；
  - `t`：单元格数据类型，遵循 **§18.18.11 `ST_CellType`**，省略时默认为 `n`（数值）；
  - 子元素顺序：`<f>`（公式）、`<v>`（值或缓存值）、`<is>`（内联字符串）、`<extLst>`。
- **ECMA-376 Part 1 §18.18.11（`ST_CellType`）**：合法枚举共 7 个值：`n`（默认数值）、`s`（共享字符串索引）、`inlineStr`（内联字符串）、`str`（公式字符串结果，见 [formulas.md](./formulas.md)）、`b`（布尔）、`e`（错误值）、`d`（ISO 8601 日期字符串）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[单元格值样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx)依次写入数值 `42.5`、布尔 `TRUE`/`FALSE`、文本 `"Hello"`、带前导单引号的文本 `"'#DIV/0!"`、公式 `=1/0`、`=NA()` 以及仅加粗的空单元格 `H1`，保存后的 `sheet1.xml` 片段：

```xml
<sheetData>
  <row r="1" spans="1:8">
    <c r="A1"><v>42.5</v></c>
    <c r="B1" t="b"><v>1</v></c>
    <c r="C1" t="b"><v>0</v></c>
    <c r="D1" t="s"><v>0</v></c>
    <c r="E1" s="1" t="s"><v>1</v></c>
    <c r="F1" t="e"><f>1/0</f><v>#DIV/0!</v></c>
    <c r="G1" t="e"><f>NA()</f><v>#N/A</v></c>
    <c r="H1" s="2"/>
  </row>
</sheetData>
```

对应 `sharedStrings.xml`：`[0] = "Hello"`，`[1] = "#DIV/0!"`。

- 数值省略 `t`：`A1` 仅写 `<c r="A1"><v>42.5</v></c>`，省略默认 `t="n"`。
- 布尔写 `1`/`0`：`B1`/`C1` 写出 `t="b"`，`<v>` 为 `1` 或 `0`。
- 文本与错误值靠 `t` 区分：`E1`（字面文本 `"#DIV/0!"`）写为 `t="s"` 指向共享字符串，`F1`（实际错误 `#DIV/0!`）写为 `t="e"`。
- 带样式空单元格无 `<v>`：`H1` 仅写出自闭合 `<c r="H1" s="2"/>`。

### 边界输入读取与重存

直接构造包含各标准 `t` 类型的单元格输入，用 Excel 打开读取对象模型的 `value` 与 `string value`（仅读取对象模型，未验证重存输出）：

| 输入 XML | Excel 对象模型读数（`value` / `string value`） |
| --- | --- |
| `<c r="A1" t="inlineStr"><is><t>InlineText</t></is></c>` | `InlineText` / `InlineText` |
| `<c r="B1" t="inlineStr"><is><t>漢</t><rPh sb="0" eb="1"><t>カン</t></rPh></is></c>` | `漢` / `漢`（同样排除 `<rPh>` 注音） |
| `<c r="C1" t="b"><v>1</v></c>` | `true` / `TRUE` |
| `<c r="D1" t="b"><v>0</v></c>` | `false` / `FALSE` |
| `<c r="E1" t="e"><v>#VALUE!</v></c>` | 错误值 / `#VALUE!` |
| `<c r="F1" t="d"><v>2026-12-15</v></c>` | Excel 解析为 1900 序列号 `46371` |
| `<c r="G1" t="n"/>` | 空值 / `""` |

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、上述各 `t` 类型边界输入的重存写出、省略 `<row r>` / `<c r>` 属性等非标准写法，以及 `t="d"` 在 1904 日期基准下或带时区 ISO 字符串的转换细节均未实测。
