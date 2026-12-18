# 形状的发光与柔化边缘

发光和柔化边缘可以同时出现。两者的半径都以 EMU 表示，只有发光允许省略半径。Excel for Mac 在样张中把发光半径设为零后，保存时省略了整个发光元素。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.26、§20.1.8.32、§20.1.8.53、§20.1.10.41 与 Part 1、Part 4 的 `dml-main.xsd` 明确了以下约束。Strict 与 Transitional 在这些约束上一致。

- 在 DrawingML Main 的 [`effectLst`](./outer-shadow.md) 中，`glow` 和 `softEdge` 各至多出现一次。`glow` 排在内外阴影之前，`softEdge` 位于列表末尾。
- 两者的 `rad` 均为 `ST_PositiveCoordinate`，整数范围是 0 到 27273042316900。`CT_GlowEffect` 的 `rad` 可省略，默认值为 0，必须包含一个 `EG_ColorChoice` 颜色元素。`CT_SoftEdgesEffect` 的 `rad` 必填，没有子元素。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

将[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的第一张表复制两次。用 AppleScript 设置三张表中 `Shape_1` 的 `glow format` 和 `soft edge format`，保存为[发光与柔化边缘样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/glow-soft-edge.xlsx)。

| 绘图文件 | 发光设置 | 柔化边缘设置 | `effectLst` 中的声明 |
| --- | --- | --- | --- |
| `drawing1.xml` | 4.5 磅，RGB(12, 34, 56) | `soft edge type2` | `glow rad="57150"` 内含 `srgbClr val="0C2238"`，随后是 `softEdge rad="31750"` |
| `drawing2.xml` | 9 磅，第二强调色 | 未设置 | 仅有 `glow rad="114300"`，内含 `schemeClr val="accent2"` |
| `drawing3.xml` | 0 磅 | `soft edge type5` | 仅有 `softEdge rad="317500"` |

### 边界输入读取与重存

重开脱敏样张，三张表的发光半径分别读回 4.5、9 和 0，柔化边缘分别读回 `soft edge type2`、`no soft edge` 和 `soft edge type5`。第二张表读回第二强调色和 RGB(233, 113, 50)，文件中保留主题色标识。重存前后三份绘图 XML 均逐字节相同。

## 未实测范围

Windows、Web、原生 Strict、组合形状、图表背景及实际绘制未实测。未在 Excel 中验证手写 `glow` 省略 `rad` 与显式写零的重存差异，也未测试超出上述样本的柔化边缘预设。
