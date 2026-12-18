# 形状、图片与连接线的样式引用

Excel for Mac 在三个对象的 `xdr:style` 中分别写出线条、填充、效果和字体引用。形状和图片选用的快速样式编号与 XML 中的四项索引不同。连接线的填充索引为零，仍带有颜色声明。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5.2.31 和 Part 1、Part 4 的 `dml-spreadsheetDrawing.xsd`、`dml-main.xsd` 对以下结构的要求一致。

- `xdr:sp`、`xdr:pic` 和 `xdr:cxnSp` 在 `xdr:spPr` 后均允许一个可选的 `xdr:style`。形状的 `xdr:txBody` 位于样式之后。
- `CT_ShapeStyle` 依次要求 `a:lnRef`、`a:fillRef`、`a:effectRef` 和 `a:fontRef` 各一次。每项都必须带 `idx`，并允许零或一个 `EG_ColorChoice` 颜色子元素。
- 线条、填充和效果使用 `CT_StyleMatrixReference`（§20.1.4.2.19、§20.1.4.2.10、§20.1.4.2.8）。`ST_StyleMatrixColumnIndex` 是无符号 32 位整数（§20.1.10.56）。填充引用中，0 和 1000 都表示无背景，1–999 引用填充样式，1001 起引用背景填充样式。
- 字体使用 `CT_FontReference`（§20.1.4.1.17）。`ST_FontCollectionIndex` 的值为 `major`、`minor` 或 `none`（§20.1.10.25）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的第一张工作表上，通过 AppleScript 将 `Shape_1` 和 `Logo` 的 `shape style` 分别设为 `shape preset32` 和 `shape preset5`。再用 `make new shape line` 从 (60, 350) 到 (260, 350) 创建直线，保留默认样式。

[样式样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shape-styles.xlsx)的 `xl/drawings/drawing1.xml` 中，各项按 `idx` 和 `a:schemeClr/@val` 列出。

| 对象 | `lnRef` | `fillRef` | `effectRef` | `fontRef` |
| --- | --- | --- | --- | --- |
| 形状 | 1 / accent3 | 3 / accent3 | 2 / accent3 | minor / lt1 |
| 图片 | 2 / accent4 | 1 / lt1 | 0 / accent4 | minor / dk1 |
| 连接线 | 2 / accent1 | 0 / accent1 | 1 / accent1 | minor / tx1 |

### 边界输入读取与重存

母本的图片没有 `xdr:style`，形状的 `lnRef` 则带有 `accent1` 和 `a:shade val="15000"`。在脱敏后的样式样张中重新读取三个对象的 `shape style`，依次得到 `shape preset32`、`shape preset5` 和 `line preset9`。重存后绘图 XML 逐字节一致。

## 未实测范围

未实测 Windows、Web、Strict 原生输出、缺少颜色的引用、其他字体索引和背景填充索引。未核对主题替换后的显示效果。
