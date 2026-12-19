# 演示文稿属性（p:presentationPr）

规范要求演示文稿属性 Part 存在，PowerPoint for Mac 可打开缺少该 Part 和关系的演示文稿，并在重存时重新生成属性 Part。实测首张幻灯片编号为 3 时，放映范围的起始索引仍为 1。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §13.3.7 要求包中有一个 Presentation Properties Part，由 Presentation Part 的隐式关系 `presProps` 指向。内容类型为 `application/vnd.openxmlformats-officedocument.presentationml.presProps+xml`。根元素使用[与主文稿相同的两种 PresentationML 命名空间](./presentation.md#规范)。示例路径为 `ppt/presProps.xml`。

- Part 1 §19.2.1.27 与附录 A.3 的 `CT_PresentationProperties` 依次允许 `prnPr`、`showPr`、`clrMru` 和 `extLst` 各至多一个。Part 4 的 Transitional `pml.xsd` 在序列开头另允许 `htmlPubPr`、`webPr` 各至多一个。
- §19.2.1.28 的打印设置的可选属性 `prnWhat` 取 slides、handouts1、handouts2、handouts3、handouts4、handouts6、handouts9、notes 或 outline，`clrMode` 取 bw、gray 或 clr。另有三个可选布尔值，末尾可有扩展列表。默认打印彩色幻灯片，不打印隐藏页，不缩放以适应纸张，不加框。
- §19.2.1.30 的放映设置中，放映模式、幻灯片选择、画笔颜色和扩展列表均可省略。可选布尔属性 `loop`、`showNarration` 默认假，`showAnimation`、`useTimings` 默认真。模式可选演讲者、浏览或展台之一。浏览模式的 `showScrollbar` 默认真。§19.2.1.18 的展台重启时长是无符号 32 位整数，单位毫秒，默认 300000。范围可选全部、起止索引或自定义放映 ID（必填无符号 32 位整数）。§19.2.1.38 的 `st` 与 `end` 均必填，类型 `ST_Index` 基于无符号 32 位整数。
- §19.2.1.23 的 `penClr` 必含一个 DrawingML 颜色。§19.2.1.4 的 `clrMru` 按附录 A.4.1 的 `CT_ColorMRU` 可含零到多个颜色。

### 图片保存设置

[MS-PPTX §2.2.7](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/3c206095-ec1d-44a8-a21d-77796c03d59e) 在 `presentationPr/extLst` 下定义两类扩展。两者都使用 [PowerPoint 2010 命名空间](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/cc915728-85a4-46a0-a07c-eb5416a5762e)。

| 扩展 URI | 元素 | 必填的 val |
| --- | --- | --- |
| `{E76CE94A-603C-4142-B9EB-6D1370010A27}` | `p14:discardImageEditData` | [§2.3.3.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/adc484a1-6e66-459b-a53b-74ff23ad806c) 的布尔值，表示保存时是否丢弃图片编辑数据 |
| `{D31A062A-798A-4329-ABDD-BBA856620510}` | `p14:defaultImageDpi` | [§2.3.3.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/50991946-13ca-4ee4-8efb-20d8f4770a17) 的无符号 32 位整数，表示保存图片时使用的默认 DPI |

### 放映与图表扩展

[MS-PPTX §2.2.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/fc79996c-7c15-4f4b-8065-4f672dd70414) 与 [§2.2.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/a504076c-0bb2-4aeb-b268-f380b71a74d0) 在 `showPr/extLst` 下定义以下扩展。§5.1 的 p14 架构导入 Transitional DrawingML。

| 扩展 URI | 元素 | 声明 |
| --- | --- | --- |
| `{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}` | `p14:browseMode` | §2.3.3.1 的可选布尔属性 `showStatus` 控制浏览模式状态栏，默认真 |
| `{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}` | `p14:laserClr` | §2.3.1.16 的激光笔颜色为 `a:CT_Color`，包含一个颜色选择项 |
| `{2FDB2607-1784-4EEB-B798-7EB5836EED8A}` | `p14:showMediaCtrls` | §2.3.3.29 的必填布尔属性 `val` 控制放映时媒体控件的可见性 |

[MS-PPTX §2.2.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-pptx/e32a99bd-3b80-4be6-97df-ad50ef6d2224) 在 `presentationPr/extLst` 下以 `{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}` 标识 `p15:chartTrackingRefBased`。§2.4.1.1、§2.4.3.1 与 §5.2 规定 `val` 是必填布尔属性，真表示图表数据点属性与数据标签跟随引用，假表示跟随图中位置。

## PowerPoint for Mac 16.115.3（16.115.26112915，zh-CN）实测

### 原生写出

以[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)为母本。通过 PowerPoint 对象模型设置窗口放映、指定范围、循环至停止、关闭旁白，指针颜色设为 RGB(12, 34, 56)。打印选项中将幻灯片加框、适应纸张、打印隐藏页设为真，保存[原生样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/show-settings.pptx)。

母本的 `firstSlideNum` 为 3。设置起始页为 2 时对象模型报错，改为 3 至 4 后成功。第一页和第二页在 `showPr` 下写为 `sldRg st="1" end="2"`。另有 `loop="1"`、空的 `browse`、`penClr` 中的 `a:srgbClr val="0C2238"` 和放映扩展列表。该列表依次写出 `browseMode showStatus="0"`、`laserClr` 内的 `a:srgbClr val="FF0000"` 和 `showMediaCtrls val="1"`。母本和原生样张根级均写出 `chartTrackingRefBased val="1"`。未写出 `prnPr`。仅对核心属性中的作者和最后修改人脱敏，其他 Part 字节未变，副本复开成功。

### 边界输入读取与重存

分别基于原生样张构造独立副本。

- 在 `showPr` 前插入 `<p:prnPr prnWhat="notes" clrMode="gray" frameSlides="1" scaleToFitPaper="1" hiddenSlides="1"/>`。无提示打开，重存保留五个属性值，三项放映扩展与图表跟踪声明均不变。
- 移除属性 Part 以及对应的主文稿关系与内容类型覆盖项。无提示打开，重存重新生成属性 Part，根下只有扩展列表，其中含 `chartTrackingRefBased val="1"`，原放映设置未恢复。

[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx) 的原生 `discardImageEditData` 值为 0，`defaultImageDpi` 为 32767。分别只将前者改为 1，或将后者改为 0、220、4294967295。四个独立副本均无提示打开，重存后每个修改值均原样保留。未验证实际图片重采样或编辑数据的去留。

## 未实测范围

未验证单独修改放映或图表扩展后的重存、放映控件显示和图表跟踪行为、Strict 重存、其他平台、实际打印输出、网页发布、最近使用颜色的写出与展台模式下的重启行为。
