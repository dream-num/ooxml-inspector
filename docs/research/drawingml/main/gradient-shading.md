# 渐变填充的方向与区域（`a:gradFill`）

Excel for Mac 用 `a:lin` 表示线性渐变，用 `a:path` 表示路径渐变。角部渐变同时写出两组矩形偏移，平铺区域的负值符合 §20.1.8.59 对向外偏移的规定。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.33 及 Part 1、Part 4 的 `dml-main.xsd` 定义了 `CT_GradientFillProperties`。子元素依次为可选的停靠点列表、可选的渐变方向或路径、可选的平铺矩形，每组最多一次。

- `gsLst` 出现时至少有两个 `gs`，每个停靠点声明位置 `pos` 与颜色。位置在 0%–100% 之间（§20.1.8.36–37）。
- `lin`、`path` 互斥。`lin` 的两个属性均可省略。`ang` 为 0 到 21599999 的整数，单位是 1/60000 度。`scaled` 为布尔值，表示角度是否随填充区域缩放（§20.1.8.41、§20.1.10.43）。
- `path` 的同名可选属性允许 `shape`、`circle` 或 `rect`。子元素 `fillToRect` 至多一个，指定渐变中心区域相对于平铺区域的偏移。`gradFill` 的直接子元素 `tileRect` 则指定平铺区域相对于形状边界的偏移（§20.1.8.31、§20.1.8.46、§20.1.8.59、§20.1.10.38）。
- 两个矩形的 `l`、`t`、`r`、`b` 都可省略，默认 0%。正值向内，负值向外。Strict 与 Transitional 均接受带百分号的字符串，Transitional 另允许千分之一百分点整数（§20.1.10.40、§22.9.2.9 及两版 `ST_Percentage`）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

将[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的第一张工作表复制两次，用 AppleScript 对三个 `Shape_1` 分别执行 `two color gradient`。[渐变样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/gradient-shading.xlsx)中三处 `a:gradFill` 均声明 `flip="none" rotWithShape="1"`，两个停靠点分别为位置 0 的 `accent1` 与位置 100000 的 `FFFFFF`。

| 文件 | 样式与变体 | 方向或路径 | 平铺矩形 |
| --- | --- | --- | --- |
| `drawing1.xml` | `diagonal up gradient` 1 | `<a:lin ang="2700000" scaled="1"/>` | `<a:tileRect/>` |
| `drawing2.xml` | `from center gradient` 1 | `path="rect"`，`fillToRect` 四边均为 50000 | `<a:tileRect/>` |
| `drawing3.xml` | `from corner gradient` 3 | `path="rect"`，`<a:fillToRect t="100000" r="100000"/>` | `<a:tileRect l="-100000" b="-100000"/>` |

### 边界输入读取与重存

重新打开脱敏样张后，三个形状的 `gradient style` 与 `gradient variant` 读数均与上表一致。重存后三个绘图 XML 均逐字节不变，空矩形、省略的边和负偏移全部保留。

## 未实测范围

未实测 Windows、Web、Strict 原生写出、`shape` 或 `circle` 路径、图表背景的原生写出和实际渲染。
