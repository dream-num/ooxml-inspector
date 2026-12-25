# 绘图对象与字符的超链接

Excel for Mac 把形状的表内跳转和图片的外部网址都写在 `xdr:cNvPr/a:hlinkClick` 对应的绘图关系中。提示文字写在链接元素的 `tooltip` 属性上。PowerPoint for Mac 重存时保留字符点击与悬停的独立目标，省略或置空关系 ID 的点击则改写为无动作。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5.2.8、§20.1.2.2.8 及 Part 1、Part 4 的 `dml-main.xsd` 定义了非视觉属性的子元素顺序。可选的 `a:hlinkClick`、`a:hlinkHover` 各至多出现一次，位于 `a:extLst` 之前。两种链接共用 `CT_Hyperlink`。

Part 1 §21.1.2.3.5、§21.1.2.3.6 和两版 XSD 的 `CT_TextCharacterProperties` 定义了字符链接。在字体声明之后、`rtl` 之前可依次声明一次 `a:hlinkClick` 和一次 `a:hlinkMouseOver`，也使用 `CT_Hyperlink`。

- **关系 ID 的正文和 XSD 有分歧。** §21.1.2.3.5 和 §20.1.2.2.23 都要求提供关系 ID，Strict 与 Transitional XSD 均将 `r:id` 标为可选。§22.8.2.1 将 `ST_RelationshipId` 定义为字符串。§20.1.3.1 的演示文稿示例使用 `<a:hlinkClick r:id="" action="ppaction://media"/>`，其中属性存在，值为空。
- 两版 XSD 中，`invalidUrl`、`action`、`tgtFrame`、`tooltip` 均为可选字符串，默认值为空串。可选布尔属性 `history` 默认为真，`highlightClick`、`endSnd` 默认为假。
- 可选子元素依次为 `a:snd` 和 `a:extLst`，各至多出现一次。§20.1.2.2.32 和 `CT_EmbeddedWAVAudioFile` 定义了声音引用，`r:embed` 必填，`name` 可选。

[MS-OI29500 对 §20.5.2.8 的说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/3d4d8b5b-07bd-48f5-8819-4c8adae68ad3)指出 Excel 不支持此处的 `hlinkHover`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的 `Sheet1` 上执行以下 VBA，保存为[超链接样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/drawing-hyperlinks.xlsx)。

```vb
ActiveSheet.Hyperlinks.Add Anchor:=ActiveSheet.Shapes("Shape_1"), Address:="", SubAddress:="Sheet1!B2", ScreenTip:="Check A & B"
ActiveSheet.Hyperlinks.Add Anchor:=ActiveSheet.Shapes("Logo"), Address:="https://example.org/help?from=chart&lang=en"
```

`xl/drawings/drawing1.xml` 中有两处 `a:hlinkClick`，图表框架没有链接。下表按 `r:id` 对照 `xl/drawings/_rels/drawing1.xml.rels`，字符串均为 XML 解码后的值。

| 对象 | `r:id` | `tooltip` | 关系的 `Target` | `TargetMode` |
| --- | --- | --- | --- | --- |
| 形状 `Shape_1` | `rId1` | `Check A & B` | `#Sheet1!B2` | 省略 |
| 图片 `Logo` | `rId3` | 省略 | `https://example.org/help?from=chart&lang=en` | `External` |

### 边界输入读取与重存

用 Excel 重新打开脱敏样张，通过 AppleScript 读取两条链接的属性。两者均为形状链接。形状的子地址为 `Sheet1!B2`，地址缺失，屏幕提示为 `Check A & B`。图片的地址为表中网址，子地址缺失，屏幕提示为空字符串。重存后上述绘图和关系文件均逐字节不变。

## 第三方生成

在 macOS 27.2.1（26B131）上使用 Python 3.9.6 和 XlsxWriter 3.2.9。从[超链接样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/drawing-hyperlinks.xlsx)提取 `xl/media/image1.png`，用 `insert_image` 分别插入新工作簿的 `Sheet1!A1` 和 `Sheet1!D8`。依次将 `url` 设为 `internal:Sheet1!B2` 和表中网址，`tip` 均设为 `A & B`。两处 `a:hlinkClick` 都写出了该提示，两条关系的目标和模式与上表一致。仅检查生成文件，未用 Excel 打开。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

在[演示文稿样张](../../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)第一页把 `Hello OOXML` 换成三个片段 `North`、` / ` 和 `South`。首尾片段的 `a:rPr` 各加 `a:hlinkClick`，提示分别为 `Detail 2`、`Detail 3`，首段点击声明后再加提示为 `Hover` 的 `a:hlinkMouseOver`。三条外部超链接关系依次为 `rId11`、`rId12`、`rId13`，目标依次为 `https://example.org/11`、`https://example.org/12`、`https://example.org/13`。

重存后两处点击和一处悬停的提示与目标均保留，关系 ID 分别改为 `rId2`、`rId4`、`rId3`。分隔文字仍无链接。

### 边界输入读取与重存

另做两份副本，分别省略两个点击声明的 `r:id` 或将其置为空串，关系表不变。两份都能打开并重存。两处点击均写为 `r:id="" action="ppaction://noaction"`，不再带提示。悬停声明仍在。

## 未实测范围

未激活链接。Windows、Web、Strict 原生输出、Excel 悬停和声音声明未实测。Excel 原生样张中的两个关系 ID 均非空，无法据此判断 Excel 如何处理省略或空的 `r:id`。
