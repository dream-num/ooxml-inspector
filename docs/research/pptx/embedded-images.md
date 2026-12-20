# 图片关系的来源

同一演示文稿的不同版式可以用相同的关系 ID 指向不同图片。母版和版式也可以通过各自的关系共享图片。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §15.2.14 将幻灯片、幻灯片母版、版式、备注页、备注母版和讲义母版列为演示文稿中图片关系的来源。§20.1.8.13 的 `a:blip` 以 `r:embed` 引用包内图片，`r:link` 是独立的链接声明。关系 ID 属于声明所在的部件。两版 XSD 中的属性组和省略规则见[图片关系](common-slide.md#图片关系)。

Strict 和 Transitional 的图片关系类型分别为 `http://purl.oclc.org/ooxml/officeDocument/relationships/image` 和 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`。

## 公开样张检查

逐一核对 Apache POI 样张中声明部件的 `r:embed`、同源关系表及 ZIP 内目标。下表路径相对于 `ppt/`。

| 样张 | 声明部件 | 关系 ID | 目标 |
| --- | --- | --- | --- |
| [2411-Performance_Up](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/2411-Performance_Up.pptx) | `slideMasters/slideMaster1.xml` 的背景 | `rId15` | `media/image1.jpeg` |
| [60810](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/60810.pptx) | `slideLayouts/slideLayout1.xml` 和 `slideLayouts/slideLayout2.xml` 的图片 | 均为 `rId2` | 依次为 `media/image2.png`、`media/image3.png` |
| [ArtisticEffectSample](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/ArtisticEffectSample.pptx) | `slideMasters/slideMaster1.xml` 和 `slideLayouts/slideLayout6.xml` 的形状填充 | 依次为 `rId11`、`rId4` | 均为 `media/image1.png` |

## 未实测范围

未确认样张生成软件版本。未解码图片或验证显示效果。PowerPoint 打开其他测试副本时超时，未实测母版或版式图片的原生写出与重存。
