# 工作表行属性（`<row>`）

`<row>` 允许不含任何 `<c>` 子节点，只要设置了行高、隐藏、整行样式或大纲分级，Excel 就会写出自闭合 `<row .../>`。读取时 `customHeight="1"` 是 `ht` 生效的必要开关：仅写 `ht` 而省略 `customHeight` 会被 Excel 忽略退回默认行高并在重存时丢弃；隐藏行若带有 `ht` 与 `customHeight="1"`，重存时保留其取消隐藏时的原行高。

## 规范

- **ECMA-376 Part 1 §18.3.1.73（`row`，`CT_Row`）**：`<row>` 是 `<sheetData>` 的直接子元素（稀疏存储；允许存在不含任何 `<c>` 子元素的空行节点）。单元格 `<c>` 的规则见 [cells.md](./cells.md)。

| 属性 | 类型 | 是否必填 | 规范默认值 | 说明 |
| --- | --- | --- | --- | --- |
| `r` | `xsd:unsignedInt` | 可选 | 隐式递增（前一行 + 1） | 1-based 行号 |
| `spans` | `ST_CellSpans` | 可选 | 无（省略） | 行块内非空列范围优化提示（如 `1:5`） |
| `s` | `xsd:unsignedInt` | 可选 | `0`（省略时无显式行样式） | 整行默认 `cellXfs` 样式索引（配合 `customFormat="1"`） |
| `customFormat` | `xsd:boolean` | 可选 | `false` | 整行是否应用自定义样式 `s` |
| `ht` | `xsd:double` | 可选 | 无（省略） | 行高（单位：pt） |
| `hidden` | `xsd:boolean` | 可选 | `false` | 行是否隐藏 |
| `customHeight` | `xsd:boolean` | 可选 | `false` | 行高 `ht` 是否为显式自定义值 |
| `outlineLevel` | `xsd:unsignedByte` | 可选 | `0` | 行分级大纲层级（`0`–`7`） |
| `collapsed` | `xsd:boolean` | 可选 | `false` | 该行所属大纲组是否折叠 |
| `thickTop` | `xsd:boolean` | 可选 | `false` | 行是否带粗上边框 |
| `thickBot` | `xsd:boolean` | 可选 | `false` | 行是否带粗下边框（属性名缩写为 `thickBot`，区别于 `<sheetFormatPr>` 的 `thickBottom`） |
| `ph` | `xsd:boolean` | 可选 | `false` | 是否显示拼音注音信息 |

### `x14ac:dyDescent` 扩展属性

[MS-XLSX §2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 允许在 `<row>` 和 `<sheetFormatPr>` 上声明 `dyDescent`，要求将其前缀列入 `mc:Ignorable`。[§5.5 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7148c81d-4d6e-4204-be07-a7c09f4277c7) 将其声明为 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac` 命名空间下的 `xsd:double`，允许零和负数。

[§2.5.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f11dfda4-46de-4035-8418-d76b0d3898f1) 规定在假设缩放为 100%、内容底端对齐时，以像素计量单元格底边到内容排版基线的垂直距离。正文还说明该属性会使 `customHeight` 为真，即使显式指定为假。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

[行列样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/rows-and-columns.xlsx)在同一张工作表中设置：第 1 行普通数据、第 2 行行高 `32`、第 3 行隐藏、第 4 行仅设整行加粗（无单元格）、第 5–6 行大纲分组（无单元格）、第 8 行仅设行高 `40`（无单元格），保存后写出的 `<sheetData>`：

```xml
<sheetData>
  <row r="1" spans="1:5"><c r="A1" t="s"><v>0</v></c><c r="E1" t="s"><v>1</v></c></row>
  <row r="2" spans="1:5" ht="32" customHeight="1"><c r="A2" t="s"><v>2</v></c></row>
  <row r="3" spans="1:5" hidden="1"><c r="A3" t="s"><v>3</v></c></row>
  <row r="4" spans="1:5" s="1" customFormat="1"/>
  <row r="5" spans="1:5" outlineLevel="1"/>
  <row r="6" spans="1:5" outlineLevel="1"/>
  <row r="8" spans="1:5" ht="40" customHeight="1"/>
</sheetData>
```

- 未修改行高、隐藏或样式的普通行（第 1 行）仅写 `r` 与 `spans`，省略其余全部默认属性。
- 整行没有任何 `<c>` 单元格（第 4、5、6、8 行）但设置了整行样式、大纲层级或自定义行高时，Excel 仍写出自闭合 `<row .../>`。
- 隐藏行（第 3 行）仅写 `hidden="1"`，不强制附带 `ht="0"`。
- 整行样式（第 4 行）同时写出 `s="1"` 与 `customFormat="1"`。

### 边界输入读取与重存

直接构造 3 组 `<row>` 输入（无 `styles.xml` 的极简工作簿），验证 `ht` 与 `customHeight` 交互的读取和原位重存行为：

| 输入 `<row>` XML | Excel 读出行高 / 隐藏 | 原位重存写出的 `<row>` |
| --- | --- | --- |
| `<row r="1" ht="36"><c r="A1"><v>1</v></c></row>`（有 `ht`，省略 `customHeight`） | 行高 `16.0`（忽略 `ht="36"`，退回默认行高） | `<row r="1" spans="1:1"><c r="A1"><v>1</v></c></row>`（`ht` 被丢弃） |
| `<row r="2" ht="36" customHeight="1"><c r="A2"><v>2</v></c></row>` | 行高生效（无 `styles.xml` 下按 4/3 换算为 `48.0`） | `<row r="2" spans="1:1" ht="48" customHeight="1"><c r="A2"><v>2</v></c></row>` |
| `<row r="4" ht="28" customHeight="1" hidden="1"/>`（隐藏且无单元格） | `hidden = true`，界面读出行高 `0.0` | `<row r="4" spans="1:1" ht="37.25" hidden="1" customHeight="1"/>`（保留取消隐藏时的原行高 `ht`） |

- `customHeight="1"` 是 `ht` 生效的必要开关；仅写 `ht` 而漏写 `customHeight="1"` 时，Excel 打开忽略 `ht` 并在重存时丢弃该属性。
- 无 `styles.xml` 时 macOS Excel 对读入的 `ht` 产生约 `4/3` 倍换算（`36 → 48`、`28 → 37.25`），与 [sheet-format-pr.md](./sheet-format-pr.md) 中 `defaultRowHeight` 的换算现象一致。
- `<row>` 允许不含任何 `<c>` 子节点，仅承载行高、隐藏、整行样式或大纲分级属性。

## Excel for Mac 16.118.1（16.118.26121929）实测

### 边界输入读取与重存

在 [单元格值样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx) 的两份副本中，第 1 行保持省略 `ht`，分别添加 `x14ac:dyDescent="0.3"` 和 `x14ac:dyDescent="-0.5"`。对应的 [工作表声明](./sheet-format-pr.md) 分别为 `0.25` 和 `0`。两份副本打开时均无修复弹窗，重存后 `<row>` 和 `<sheetFormatPr>` 均省略 `x14ac:dyDescent`。

## 未实测范围

Windows Excel、Excel for the Web、Strict 工作簿写出、`collapsed="1"`、`thickTop` / `thickBot` 与 `ph` 的原生写出与重存行为均未实测。`x14ac:dyDescent` 仅实测上述两组组合，Excel 对非有限字面量（`INF`、`-INF`、`NaN`）的处理、单独声明时的行为、对 `customHeight`、视觉布局和行高渲染的影响均未实测。
