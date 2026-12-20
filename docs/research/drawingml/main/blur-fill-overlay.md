# 效果列表中的模糊与填充叠加

母版和版式中的渐变填充可以声明在效果列表内，与形状自身的填充分开。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.15、§20.1.8.26、§20.1.8.29 及 Part 1、Part 4 的 `dml-main.xsd` 规定，`a:effectLst` 在发光之前依次允许 `a:blur` 与 `a:fillOverlay` 各零次或一次。两者与[图片效果](blip-effects.md#规范)复用相同的类型。

- `CT_BlurEffect` 没有子元素。可选的 `rad` 为 0 至 27273042316900 EMU，默认值为 0。可选的 `grow` 为布尔值，默认为 true。
- `CT_FillOverlayEffect` 的 `blend` 必填，取 `over`、`mult`、`screen`、`darken` 或 `lighten`。必须包含一个填充子元素，允许 `noFill`、`solidFill`、`gradFill`、`blipFill`、`pattFill` 或 `grpFill`。

## 样张与片段校验

用 lxml 在两版 XSD 中临时为 `CT_EffectList` 声明全局元素 `effectLst`。在 `blend="mult"` 且内含 `noFill` 的填充叠加前分别插入以下模糊声明，两版结果一致。

| 通过 | 未通过 |
| --- | --- |
| 空元素、`rad="0" grow="0"`、`rad="27273042316900" grow="true"` | `rad="-1"`、`grow="yes"` |

解包以下 Apache POI 样张，九处填充叠加均声明 `blend="mult"`，内含 `gradFill`。在 Part 4 XSD 中临时为 `CT_FillOverlayEffect` 声明全局元素 `fillOverlay` 后，九个片段均通过校验。

- [aascu.org 演示文稿](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/aascu.org_workarea_downloadasset.aspx_id%3D5864.pptx) 的母版文件编号为 1、5，版式文件编号为 1、9、49、57。
- [GeomLec1.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/ae.ac.uaeu.faculty_nafaachbili_GeomLec1.pptx) 的母版文件编号为 1，版式文件编号为 1、9。

## 未实测范围

未确认样张生成软件版本，未观察到效果列表中模糊的原生实例。PowerPoint 打开其他测试副本时超时，未实测这两种效果的写出、重存与显示。
