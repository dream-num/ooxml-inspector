# 倒影

主题、母版和版式都能直接声明倒影。样张中有向下翻转的负缩放，也有渐变终点不透明度接近零但非零的声明。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.26、§20.1.8.50 与 Part 1、Part 4 的 `dml-main.xsd` 规定，`a:effectLst` 在预设阴影之后、柔化边缘之前允许一个可选的 `a:reflection`。`CT_ReflectionEffect` 没有子元素，以下属性均可省略。

| 属性 | 含义与取值 |
| --- | --- |
| `blurRad`、`dist` | 模糊半径、距离，非负 EMU |
| `dir`、`fadeDir` | 偏移方向、渐变方向，单位为 1/60000 度，范围为 0 至 21599999 |
| `stA`、`endA`、`stPos`、`endPos` | 起止不透明度和位置，均为 0% 至 100% |
| `sx`、`sy` | 水平、垂直缩放，可为负百分比 |
| `kx`、`ky` | 水平、垂直倾斜，单位为 1/60000 度，范围为 −5399999 至 5399999 |
| `algn`、`rotWithShape` | 矩形对齐位置、是否随形状旋转 |

`algn` 取 `tl`、`t`、`tr`、`l`、`ctr`、`r`、`bl`、`b` 或 `br`。XSD 默认值中，`algn` 为 `b`，`rotWithShape` 为 `true`，`fadeDir` 为 `5400000`。`stA`、`endPos`、`sx` 和 `sy` 默认为 `100%`，`stPos` 与 `endA` 为 `0%`，其余数值属性为 `0`。

Strict 的百分比须带 `%`，Transitional 还可写成千分之一百分点的整数。

## 公开样张检查

在第四版 `dml-main.xsd` 中临时为 `CT_ReflectionEffect` 声明全局元素 `reflection`，用 lxml 单独校验解包后的倒影片段。

- [Apache POI sample.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/sample.pptx) 的 `ppt/theme/theme1.xml` 写有 `stA="25000"`、`endPos="28000"` 和 `sy="-100000"`，省略了 `endA`。
- [Apache POI themes.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/themes.pptx) 的 `ppt/slideMasters/slideMaster5.xml` 写有 `endA="300"`、`sy="-90000"` 和 `rotWithShape="0"`。这两个文件中的三处倒影均通过 Transitional 校验。
- [Open XML SDK Strict 样张](https://github.com/dotnet/Open-XML-SDK/blob/431ab05cf160248cc3885a4a766026d4f8243792/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/O14ISOStrict/PowerPoint/webPr-WebProperties-ImageTargetResolution-imgsz-1024x786.pptx) 的 `ppt/slides/slide1.xml` 中，倒影的 `stA="50000"`、`endA="300"`、`endPos="90000"` 和 `sy="-100000"` 未带百分号，片段未通过 Strict 校验。

## 未实测范围

未确认样张生成软件的版本。PowerPoint 打开其他测试副本时超时，未实测 Office 对倒影的写出、重存及显示效果。
