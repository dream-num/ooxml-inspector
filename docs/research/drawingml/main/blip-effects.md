# 图片效果

同一张图片可以声明多项效果。Excel 将灰度和亮度调整写成相邻的 `a:grayscl`、`a:lum`，将指定透明色写成 `a:clrChange`。只调整亮度时，`a:lum` 可以没有 `contrast` 属性。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.13、§A.4.1 及 Part 4 的 `dml-main.xsd` 中，`CT_Blip` 依次包含零个或多个图片效果和可选的 `a:extLst`。效果可以重复，元素属于 DrawingML Main 命名空间。下表按 Part 1 §20.1.8 的子条款列出效果的局部约束。

| 条款 | 效果 | 属性与子元素 |
| --- | --- | --- |
| 1、11 | `alphaBiLevel`、`biLevel` | `thresh` 必填，范围为 0% 至 100%，分别用于不透明度和亮度 |
| 2、3、34 | `alphaCeiling`、`alphaFloor`、`grayscl` | 无属性和子元素 |
| 4、18 | `alphaInv`、`clrRepl` | 前者允许零或一个颜色，后者要求一个颜色 |
| 5、20 | `alphaMod` | 必须有一个 `cont`，其中允许零个或多个效果。容器的 `name` 可选，`type` 可选，取 `sib`（默认）或 `tree` |
| 6、8 | `alphaModFix`、`alphaRepl` | 前者的乘数 `amt` 非负，默认 100%，可超过 100%。后者的 `a` 必填，范围为 0% 至 100% |
| 15 | `blur` | `rad` 为 0 至 27273042316900 EMU，默认 0。`grow` 为布尔值，默认 true |
| 16、17、19 | `clrChange` | 依次包含一个 `clrFrom` 和一个 `clrTo`，各含一个颜色。`useA` 为布尔值，默认 true |
| 23 | `duotone` | 依次给出两个颜色 |
| 29 | `fillOverlay` | 恰有一个填充。`blend` 必填，取 `over`、`mult`、`screen`、`darken` 或 `lighten` |
| 39、42、60 | `hsl`、`lum`、`tint` | `hsl` 有 `hue`、`sat`、`lum`，`lum` 有 `bright`、`contrast`，`tint` 有 `hue`、`amt`。各属性可省略，默认均为零。除色相角外，其余属性范围为 −100% 至 100% |

Part 1 §20.1.10.24、§20.1.10.41、§20.1.10.43–45、§22.9.2.3、§22.9.2.10–11 及 Part 4 的同名简单类型规定了计量和词法。色相角 `hue` 的单位为 1/60000 度，范围为 0 至 21599999。Strict 百分比带 `%`，Transitional 也允许用千分之一百分点的整数表示。带 `%` 的固定范围百分比最多有两位小数，`alphaModFix/@amt` 使用的非负百分比没有这个小数位限制。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

从[图片压缩样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/picture-compression.xlsx)的独立副本开始。通过 AppleScript 读取三张图片的 `picture format`，初始颜色类型均为自动，亮度、对比度均为 0.5。保持 `Logo` 不变，对另外两张图片分别执行以下操作，保存为[图片效果样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/picture-effects.xlsx)。

| 图片 | 按顺序执行的操作 | `xl/drawings/drawing1.xml` 中的效果 |
| --- | --- | --- |
| DpiGrid | 设为灰度，再设置亮度 0.7、对比度 0.35 | `grayscl` 后为 `lum bright="40000" contrast="-30000"` |
| PrintGrid | 指定透明色 RGB(30, 45, 145)，启用透明背景，再设为黑白 | `clrChange` 后为 `biLevel thresh="50000"` |

`DpiGrid` 的亮度和对比度回读约为 0.7、0.35。`PrintGrid` 的 `clrFrom` 与 `clrTo` 都含 `srgbClr val="1E2D91"`，只有目标颜色含 `alpha val="0"`，`clrChange` 省略 `useA`。两张图片的效果均排在原有的[压缩设置](./blip-compression.md)之前。

### 边界输入读取与重存

另用独立副本对照写出结果。

- 单设亮度 0.7 或对比度 0.35 时，`lum` 只写对应的 `bright="40000"` 或 `contrast="-30000"`。亮度和对比度分别设为 0、1 时写出 −100000、100000，交换输入后两个值也交换。
- 先调亮度与对比度，再设灰度，回读的两个数值都恢复为 0.5，文件只留下 `grayscl`。设为水印时回读约为 0.85、0.15，写出 `lum bright="70000" contrast="-70000"`。
- 将 `PrintGrid` 的 `fill format` 透明度设为 0.25，读回 0.25。`xdr:spPr` 下的纯色填充含 `alpha val="75000"`，`a:blip` 下没有新增效果。
- 将灰度加亮度调整和黑白两张图片的颜色类型恢复为自动，亮度和对比度恢复为 0.5 后保存，原有的 `grayscl`、`lum`、`biLevel` 均消失。

分别重存组合样张、脱敏后样张、单属性、端点、先调亮度再设灰度、水印和填充透明度七份文件。逐份对比重存前后的绘图 XML，21 个 `a:blip` 元素均逐字节一致。

## 未实测范围

未实测 Windows、Web、Strict 原生写出、重复效果的重存或渲染结果。上述原生图片效果只覆盖 `grayscl`、`lum`、`clrChange` 和 `biLevel`，其余效果的约束取自规范。
