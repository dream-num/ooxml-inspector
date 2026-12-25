# 预设阴影

预设阴影同时声明预设名称和颜色，还可以独立指定阴影的距离和方向。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.8.26、§20.1.8.49、§20.1.10.51 和 Part 1、Part 4 的 `dml-main.xsd` 定义了 `CT_PresetShadowEffect`。在 `a:effectLst` 中，`a:prstShdw` 可出现零次或一次，排在[外阴影](outer-shadow.md)之后、[倒影](reflection.md)之前。

- `prst` 必填。两版的 `ST_PresetShadowVal` 均为 `xsd:token` 枚举，取 `shdw1` 至 `shdw20`，序号不带前导零。
- `dist` 和 `dir` 均可省略，默认值为零。距离为 0 至 27273042316900 EMU，方向为 0 至 21599999，单位为 1/60000 度。
- 必须有且仅有一个 `EG_ColorChoice` 颜色子元素。

## 公开样张检查

解包 [Open XML SDK 的 o09_Performance_typical.pptx](https://github.com/dotnet/Open-XML-SDK/blob/431ab05cf160248cc3885a4a766026d4f8243792/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestFiles/o09_Performance_typical.pptx)，在 `ppt/slides/slide8.xml` 发现以下声明。在第四版 Part 4 的 `dml-main.xsd` 中临时为 `CT_PresetShadowEffect` 声明全局元素 `prstShdw`，该片段通过 lxml 校验。

```xml
<a:prstShdw prst="shdw13" dist="53882" dir="13500000">
  <a:schemeClr val="bg2"/>
</a:prstShdw>
```

## 未实测范围

未确认样张生成软件版本。未观察到 Strict 原生实例。PowerPoint 打开其他测试副本时超时，未实测预设阴影的原生写出、重存与显示效果。
