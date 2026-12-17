# 样式表边框（`<borders>` / `<border>`）

Excel 对默认空边框（`borders[0]`）仍显式写出 5 个自闭合空侧边元素，默认边框色记作 `<color indexed="64"/>`；对角线方向由 `<border>` 的 `diagonalUp` / `diagonalDown` 控制，线型与颜色统一写在 `<diagonal>` 子元素中。

## 规范

- **ECMA-376 Part 1 §18.8.5（`borders`，`CT_Borders`）**：`<styleSheet>` 的可选直接子元素，含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<border>` 子元素。
- **ECMA-376 Part 1 §18.8.4（`border`，`CT_Border`）与 Part 4 Transitional XSD**：同时用于 `<borders>` 子项与 `<dxf>` 差量格式中的 `<border>`。含可选布尔属性 `diagonalUp`、`diagonalDown`、`outline`（XSD `default="true"`），以及可选侧边子元素（类型均为 `CT_BorderPr`，每个至多出现一次）：
  - Strict：`start`、`end`、`top`、`bottom`、`diagonal`、`vertical`、`horizontal`；
  - Transitional：`start`、`end`、`left`、`right`、`top`、`bottom`、`diagonal`、`vertical`、`horizontal`。
- **`CT_BorderPr` 与 `ST_BorderStyle`（ECMA-376 Part 1 §18.18.3）**：含可选属性 `style`（`ST_BorderStyle`，共 14 个枚举值：`none`、`thin`、`medium`、`dashed`、`dotted`、`thick`、`double`、`hair`、`mediumDashed`、`dashDot`、`mediumDashDot`、`dashDotDot`、`mediumDashDotDot`、`slantDashDot`；XSD `default="none"`）与可选子元素 `<color>`（`CT_Color`，`minOccurs="0" maxOccurs="1"`，见[颜色定义](./colors.md)）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[边框样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/borders.xlsx)中对单元格设置四边混合线型（上细、下双线、左中虚线、右红色粗线）以及上对角、下对角与双对角线后，Excel 写出的典型 `<border>` 记录如下：

```xml
<border><left/><right/><top/><bottom/><diagonal/></border>
<border>
  <left style="mediumDashed"><color indexed="64"/></left>
  <right style="thick"><color rgb="FFFF0000"/></right>
  <top style="thin"><color indexed="64"/></top>
  <bottom style="double"><color indexed="64"/></bottom>
  <diagonal/>
</border>
<border diagonalUp="1"><left/><right/><top/><bottom/><diagonal style="thin"><color rgb="FF0000FF"/></diagonal></border>
<border diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="dotted"><color rgb="FF008000"/></diagonal></border>
<border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="thin"><color indexed="64"/></diagonal></border>
```

- `borders[0]` 为默认空边框，仍显式写出 5 个自闭合空侧边元素 `<left/><right/><top/><bottom/><diagonal/>`（无 `style` 也无 `<color>`）。
- 默认边框色使用 `<color indexed="64"/>`（系统前景色）；自定义色使用 8 位 `rgb` 或 `theme` + `tint`。
- 对角线方向由 `<border>` 上的 `diagonalUp="1"` / `diagonalDown="1"` 决定，线型和颜色统一放在 `<diagonal>` 子元素中；双对角线同时写出 `diagonalUp="1" diagonalDown="1"`。
- 常规写出省略 `outline` 属性（遵循规范默认 `true`）。

## 未实测范围

Windows Excel、Excel for the Web、Strict OOXML 的 `<start>`/`<end>` 写出、`<vertical>`/`<horizontal>` 内部边框写出、`outline="0"`、除 `thin`/`medium`/`thick`/`double`/`dotted`/`mediumDashed` 外的其余 8 种 `ST_BorderStyle` 枚举写出，以及边界边框输入的读取与重存行为均未实测。
