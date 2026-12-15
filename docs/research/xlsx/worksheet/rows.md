# SpreadsheetML `<row>` 行级属性规范与 Excel 实测记录

本文档记录 `<sheetData>` 中 `<row>` 行级属性（行高、隐藏、整行样式、大纲分级等）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。单元格 `<c>` 的解析规则另见 [cells.md](./cells.md)。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、`collapsed="1"`、`thickTop` / `thickBot`、`ph` 的原生写出与重存行为。

---

## 1. 元素位置与属性定义

### 规范条款
- **ECMA-376 Part 1 §18.3.1.73（`row`，`CT_Row`）**：
  - `<row>` 是 `<sheetData>` 的直接子元素（稀疏存储；允许存在不含任何 `<c>` 子元素的空行节点）。
  - XSD 属性定义：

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
| `thickBot` | `xsd:boolean` | 可选 | `false` | 行是否带粗下边框（注意属性名缩写为 `thickBot`，区别于 `<sheetFormatPr>` 的 `thickBottom`） |
| `ph` | `xsd:boolean` | 可选 | `false` | 是否显示拼音注音信息 |

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）

在同一张工作表中设置：第 1 行普通数据、第 2 行行高 `32`、第 3 行隐藏、第 4 行仅设整行加粗（无单元格）、第 5–6 行大纲分组（无单元格）、第 8 行仅设行高 `40`（无单元格），Excel 实际写出的 `<sheetData>`：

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

观察到的关键事实：
1. 未修改行高、隐藏或样式的普通行（第 1 行）仅写 `r` 与 `spans`，省略其余全部默认属性。
2. 即使整行没有任何 `<c>` 单元格（第 4、5、6、8 行），只要设置了整行样式、大纲层级或自定义行高，Excel 仍会写出自闭合 `<row .../>`。
3. 手动隐藏行（第 3 行）仅写 `hidden="1"`，不强制附带 `ht="0"`。
4. 整行样式（第 4 行）同时写出 `s="1"` 与 `customFormat="1"`。

---

## 3. `ht` 与 `customHeight` 交互的读取和重存行为

### Excel 实测（Mac Excel `16.115.3`）

构造 3 种 `<row>` 组合测试 Excel 读取与原位重存行为：

| 输入 `<row>` XML | Excel 读出行高 / 隐藏 | 原位重存写出的 `<row>` |
| --- | --- | --- |
| `<row r="1" ht="36"><c r="A1"><v>1</v></c></row>`（有 `ht`，省略 `customHeight`） | 行高 `16.0`（忽略 `ht="36"`，退回默认行高） | `<row r="1" spans="1:1"><c r="A1"><v>1</v></c></row>`（`ht` 被丢弃） |
| `<row r="2" ht="36" customHeight="1"><c r="A2"><v>2</v></c></row>` | 行高生效（无 `styles.xml` 下按 4/3 换算为 `48.0`） | `<row r="2" spans="1:1" ht="48" customHeight="1"><c r="A2"><v>2</v></c></row>` |
| `<row r="4" ht="28" customHeight="1" hidden="1"/>`（隐藏且无单元格） | `hidden = true`，UI 读出行高 `0.0` | `<row r="4" spans="1:1" ht="37.25" hidden="1" customHeight="1"/>`（保留取消隐藏时的原行高 `ht`） |

结论：
- 在 Excel 中，`customHeight="1"` 是行高 `ht` 生效的关键开关；导出工具若只写 `ht` 而漏写 `customHeight="1"`，Excel 打开时会忽略 `ht`。因此检查库必须同时如实保留 `ht` 与 `customHeight` 两个字段，便于测试与校验捕获此类遗漏。
- `<row>` 允许不含任何 `<c>` 子节点，仅记录行级属性（行高、隐藏、样式、分组），解析 `<sheetData>` 时不能只保留含单元格的行。
