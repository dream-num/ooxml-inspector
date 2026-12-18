# 三维形状的斜面、拉伸与轮廓

Excel for Mac 将默认尺寸的圆形顶端斜面写成 `<a:bevelT/>`，未设置斜面的形状则省略该元素。形状的 `sp3d` 可以独立于[三维场景](./scene3d.md)出现。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.2.2.22、§20.1.2.2.35、§20.1.4.1.11、§20.1.5.12 和 Part 1、Part 4 的 `dml-main.xsd` 明确规定了三维形状属性。Strict 和 Transitional 的 `CT_Shape3D` 结构、属性与默认值相同。

- 在绘图和图表的 `spPr`、主题的 `effectStyle` 中，DrawingML Main 的 `sp3d` 至多出现一次。若同时声明 `scene3d`，则 `scene3d` 在前。组合形状自身的 `grpSpPr` 不允许 `sp3d`。
- `sp3d` 依次允许 `bevelT`、`bevelB`、`extrusionClr`、`contourClr`、`extLst`，各至多一次。两个颜色容器一旦出现，各自必须包含一种 `EG_ColorChoice` 颜色。扩展列表中的 `ext` 必须声明 `uri`。
- 顶部和底部斜面均使用 `CT_Bevel`，不含子元素。下表中的属性全部可省略。依据为 §20.1.5.3–4、§20.1.5.6–7、§20.1.5.12、§20.1.10.9、§20.1.10.16、§20.1.10.41、§20.1.10.49 及 §A.4.1。

| 属性 | 允许的值 | 默认值 |
| --- | --- | --- |
| `sp3d@z` | EMU 整数（−27273042329600 到 27273042316900）或带单位的度量值（§22.9.2.15） | 0 |
| `sp3d@extrusionH`、`sp3d@contourW` | 拉伸高度和轮廓宽度，0 到 27273042316900 的 EMU 整数 | 0 |
| `sp3d@prstMaterial` | 15 种材质预设之一，软金属对应 `softmetal` | `warmMatte` |
| `bevelT`、`bevelB` 的 `w`、`h` | 宽、高与拉伸高度使用相同的取值范围和单位 | 76200 |
| `bevelT`、`bevelB` 的 `prst` | 12 种斜面预设之一 | `circle` |

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)中复制第一张表两次。用 AppleScript 设置各表 `Shape_1` 的 `threeD format`，生成[斜面与材质样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shape-bevels.xlsx)。下表输入尺寸均为磅。

| 绘图文件 | 设置 | `sp3d` 写出结果 |
| --- | --- | --- |
| `drawing1.xml` | Z 距离 −3、拉伸深度 12、轮廓宽度 2.5、软金属。顶端凸面宽 5、高 3，底端斜坡宽 4.5、高 2 | `z="-38100" extrusionH="152400" contourW="31750" prstMaterial="softmetal"`。`bevelT` 为 `convex`，宽高 63500、38100。`bevelB` 为 `slope`，宽高 57150、25400 |
| `drawing2.xml` | 只设置顶端斜面为圆形 | 仅含 `<a:bevelT/>`，省略斜面各属性 |
| `drawing3.xml` | Z 距离 10、拉伸深度 7、材质 `plastic2` | `z="127000" extrusionH="88900" prstMaterial="plastic"`，无子元素 |

第一张表另将拉伸色设为第三强调色、轮廓色设为第二强调色。`extrusionClr` 和 `contourClr` 各含一个 `schemeClr`，`val` 依次为 `accent3`、`accent2`。第二张表的对象模型读出圆形顶端斜面宽高均为 6 磅，底端无斜面。脱敏后重新打开，三张表的尺寸、材质与斜面读数不变，再保存后三份绘图 XML 逐字节相同。

[主题版本 124226 重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-124226.xlsx)的第三项 `effectStyle` 也带有 `sp3d`，其中 `bevelT` 只写出 `w="63500" h="25400"`。

### 边界输入读取与重存

分别复制三份斜面与材质样张，每份只改一处。三份均能打开并保存。

- 在 `drawing2.xml` 的空 `bevelT` 中显式声明 `w="76200" h="76200" prst="circle"`，重存后又变为 `<a:bevelT/>`。
- 把 `drawing1.xml` 的 `z` 改为 `-3pt`，重存后为 `-38100`。
- 删除 `drawing3.xml` 中同级的 `scene3d`，重存后仍省略 `scene3d`，`sp3d` 的三个属性不变。

## 未实测范围

Windows、Web、Strict 原生写出、图表和文本框中的三维形状、其余材质与斜面组合、扩展和实际绘制均未实测。
