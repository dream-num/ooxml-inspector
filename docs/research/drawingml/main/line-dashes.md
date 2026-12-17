# DrawingML 虚线与线条连接方式

Excel for Mac 的 12 种线型设置覆盖了 11 个预设值。方点和圆点均写出 `dot`，两者通过线帽属性 `cap` 区分。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.2.2.24 与 Part 1、Part 4 的 `dml-main.xsd` 规定，线条 `a:ln` 的虚线和连接方式依次出现在填充之后、线端装饰之前。两组都可省略，每组最多一个元素。

- `prstDash` 与 `custDash` 互斥。`prstDash` 的可选属性 `val` 取自 `ST_PresetLineDashVal`，共 11 项，见下表（§20.1.8.48、§20.1.10.48）。
- `custDash` 包含零到多个有序的 `ds`。每项必须声明线段长度 `d` 和间隔长度 `sp`，二者均相对于线宽（§20.1.8.21–22）。
- 连接方式可选 `round`、`bevel` 或 `miter`。仅 `miter` 可带斜接限制 `lim`（§20.1.8.9、§20.1.8.43、§20.1.8.52）。
- `d`、`sp` 和 `lim` 均为 `ST_PositivePercentage`，允许零和超过 100% 的值。Strict 和 Transitional 都接受非负百分数字符串。Transitional 还接受 0–2147483647 的整数，单位为千分之一百分点（§20.1.10.45、§22.9.2.11 和两版 XSD）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)第一张表中添加 12 条直线，分别设置 `line format` 的 `dash style`。[线型样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/line-dashes.xlsx)的 `xl/drawings/drawing1.xml` 中，12 个 `xdr:cxnSp` 按添加顺序写出以下声明。

| 线型（省略 `line dash style` 前缀） | `a:prstDash/@val` | `a:ln/@cap` |
| --- | --- | --- |
| solid | `solid` | 省略 |
| square dot | `dot` | `sq` |
| round dot | `dot` | `rnd` |
| dash | `dash` | 省略 |
| dash dot | `dashDot` | 省略 |
| dash dot dot | `sysDashDotDot` | 省略 |
| long dash | `lgDash` | 省略 |
| long dash dot | `lgDashDot` | 省略 |
| long dash dot dot | `lgDashDotDot` | 省略 |
| system dash | `sysDash` | 省略 |
| system dot | `sysDot` | 省略 |
| system dash dot | `sysDashDot` | 省略 |

线型样张的 `xl/theme/theme1.xml` 中，Office 主题的三条线均声明 `<a:miter lim="800000"/>`。对照[另一工作簿的 Office 和 Crop 主题](../theme.md#原生写出)，Office 同样写出该限制，Crop 的三条线均省略连接方式。

### 边界输入读取与重存

重新打开脱敏样张，12 条直线的 `dash style` 读数均与设置一致。重存后的 `drawing1.xml` 与重存前逐字节相同。

## 未实测范围

未实测 Windows、Web、Strict 原生写出、自定义虚线、空预设、`round` 和 `bevel` 连接方式的原生写出或实际绘制。
