# 绘图效果列表与外阴影

Excel for Mac 把外阴影的水平和垂直偏移写成距离与方向。设置模糊半径为零、随形状旋转后，样张中省略了这两个属性，重开时的读数与规范默认值一致。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.26、§20.1.8.45 及 Part 1 和 Part 4 的 `dml-main.xsd` 定义了效果列表和外阴影。

- `CT_ShapeProperties` 与 `CT_GroupShapeProperties` 中的 `effectLst`、`effectDag` 可省略且互斥。`effectLst` 依次允许 `blur`、`fillOverlay`、`glow`、`innerShdw`、`outerShdw`、`prstShdw`、`reflection`、`softEdge`，每项零到一次。
- `outerShdw` 必须声明一个颜色（`EG_ColorChoice`，§20.1.2.3）。所有属性均可省略。`blurRad`、`dist` 是 0–27273042316900 的 EMU 整数，默认均为 0（§20.1.10.41）。
- 方向 `dir`、倾斜角 `kx` 和 `ky` 都以 1/60000 度为单位，默认均为 0。方向在 0 到 21599999 之间，倾斜角严格大于 −5400000 且小于 5400000（§20.1.10.43、§20.1.10.23）。
- 水平和垂直缩放 `sx`、`sy` 可为负，默认均为 100%。Strict 和 Transitional 均允许百分数字符串，Transitional 另允许以千分之一百分点表示的有符号 32 位整数（§20.1.10.40、§22.9.2.9）。对齐方式 `algn` 使用九个矩形对齐值，默认 `b`（§20.1.10.52）。布尔属性 `rotWithShape` 默认为真。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

将[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的第一张表复制两次。用 AppleScript 设置 `Shape_1` 的 `shadow format`，得到[外阴影样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/outer-shadow.xlsx)。

| 文件 | 操作 | 形状的 `a:effectLst` |
| --- | --- | --- |
| `drawing1.xml` | 外阴影向右 3 磅、向下 4 磅，模糊半径 4.5 磅，颜色为 RGB(12, 34, 56)，透明度 25%，关闭随形状旋转 | `outerShdw` 声明 `blurRad="57150" dist="63500" dir="3187822" rotWithShape="0"`。颜色为 `srgbClr` 的 `0C2238`，带 `<a:alpha val="75000"/>` |
| `drawing2.xml` | 外阴影向左 6 磅，垂直偏移和模糊半径均为 0，`size` 设为 1.2，开启随形状旋转 | `outerShdw` 声明 `dist="76200" dir="10800000" sx="1200" sy="1200"`。颜色为三个分量均为 0 的 `scrgbClr` |
| `drawing3.xml` | 关闭阴影 | 省略整个效果列表 |

### 边界输入读取与重存

重开脱敏样张，第一张表的水平、垂直偏移读数分别约为 2.99998 和 4.00001 磅，模糊半径为 4.5 磅，透明度为 0.25。第二张表的偏移约为 −6 和 0 磅，模糊半径为 0，随形状旋转为真，`size` 约为 1.2。第三张表阴影不可见。三个绘图 XML 重存前后逐字节一致。

## 未实测范围

未实测 Windows、Web、Strict 原生输出、倾斜角、负缩放、组合形状与图表的原生外阴影写出及渲染。
