# 嵌入字体

公开样张中的三种字体共引用六个字体部件。第一项只有粗体，第二项只有常规体，第三项有四种字形。关系表的排列顺序与字形声明顺序不同。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §13.3.6、§15.2.13、§19.2.1.1–2、§19.2.1.9–10、§19.2.1.13、§19.2.1.16、§19.2.1.29 以及 Part 1 和 Part 4 的 `pml.xsd` 规定了字体列表与包内关系。

- `p:embeddedFontLst` 位于 `p:notesSz` 之后、`p:custShowLst` 之前，可省略或包含零到多个 `p:embeddedFont`。
- 每个条目以必填的 `p:font` 开始，采用 [DrawingML 字体声明](../drawingml/main/text-fonts.md)的 `CT_TextFont`。必填属性为 `typeface`。`panose`、`pitchFamily`、`charset` 可选，后两项默认分别为 0、1。
- 后续的 `regular`、`bold`、`italic`、`boldItalic` 按此顺序各零到一次。每个已声明的字形都必须带 `r:id`。两版 `shared-relationshipReference.xsd` 中的 `ST_RelationshipId` 基于 `xsd:string`，未限制最短长度或折叠空白。空串与带空格的字符串能通过该类型的词法校验，不代表存在对应关系。Strict 的关系命名空间是 `http://purl.oclc.org/ooxml/officeDocument/relationships`，Transitional 为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships`。
- 演示文稿主部件通过显式 `font` 关系指向包内字体部件。§15.2.13 列出的演示文稿可用内容类型为 `application/x-fontdata` 和 `application/x-font-ttf`。

## 公开文件检查

[Apache POI 的 placeholder-layout-color.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/placeholder-layout-color.pptx) 使用 Transitional 命名空间。`ppt/presentation.xml` 通过了 Part 4 的 `pml.xsd` 校验（lxml 6.1.1、libxml2 2.14.6），根属性 `embedTrueTypeFonts` 与 `saveSubsetFonts` 均为 `1`。

| 字体 | 常规 | 粗体 | 斜体 | 粗斜体 |
| --- | --- | --- | --- | --- |
| Arial Black | 省略 | rId4 | 省略 | 省略 |
| Krona One | rId5 | 省略 | 省略 | 省略 |
| Roboto | rId6 | rId7 | rId8 | rId9 |

在 `ppt/_rels/presentation.xml.rels` 中，六条字体关系依次为 rId8、rId7、rId6、rId5、rId4、rId9。按声明中的 rId4 至 rId9 查询，目标依次为 `ppt/fonts/font1.fntdata` 至 `ppt/fonts/font6.fntdata`。包为 `fntdata` 声明了默认内容类型 `application/x-fontdata`。

## 未实测范围

仅检查 ZIP 目录、XML 与关系，未解析字体数据或验证安装和显示。未确认样张生成软件版本。PowerPoint 打开其他测试副本时超时，无法访问窗口确认状态，未实测原生写出、重存、空串或带空格的关系 ID、Strict 输出或字体子集处理。
