# 绘图对象与字符的超链接

Excel for Mac 把形状的表内跳转和图片的外部网址都写在 `xdr:cNvPr/a:hlinkClick` 对应的绘图关系中。字符点击未声明 `ppaction://hlinksldjump` 且省略或置空 `r:id` 时，PowerPoint for Mac 16.115.3 会在重存时将动作改写为 `ppaction://noaction`。PowerPoint for Mac 16.118.1 对形状和文字的下一页动作写出 `r:id=""`，对省略或置空 `r:id` 的指定页动作则在仅有一条 `slide` 关系时补出引用，没有该关系时提示修复。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5.2.8、§20.1.2.2.8 及 Part 1、Part 4 的 `dml-main.xsd` 定义了非视觉属性的子元素顺序。可选的 `a:hlinkClick`、`a:hlinkHover` 各至多出现一次，位于 `a:extLst` 之前。两种链接共用 `CT_Hyperlink`。

Part 1 §21.1.2.3.5、§21.1.2.3.6 和两版 XSD 的 `CT_TextCharacterProperties` 定义了字符链接。在字体声明之后、`rtl` 之前可依次声明一次 `a:hlinkClick` 和一次 `a:hlinkMouseOver`，也使用 `CT_Hyperlink`。

- **关系 ID 的正文和 XSD 有分歧。** §21.1.2.3.5 的字符点击和 §20.1.2.2.23 的对象悬停都要求提供关系 ID，Strict 与 Transitional XSD 均将 `r:id` 标为可选。§22.8.2.1 将 `ST_RelationshipId` 定义为字符串。§20.1.3.1 的演示文稿示例使用 `<a:hlinkClick r:id="" action="ppaction://media"/>`，其中属性存在，值为空。
- 两版 XSD 中，`invalidUrl`、`action`、`tgtFrame`、`tooltip` 均为可选字符串，默认值为空串。可选布尔属性 `history` 默认为真，`highlightClick`、`endSnd` 默认为假。
- 可选子元素依次为 `a:snd` 和 `a:extLst`，各至多出现一次。§20.1.2.2.32 和 `CT_EmbeddedWAVAudioFile` 定义了声音引用，`r:embed` 必填，`name` 可选。

[MS-OI29500 对 §20.5.2.8 的说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/3d4d8b5b-07bd-48f5-8819-4c8adae68ad3)指出 Excel 不支持此处的 `hlinkHover`。

**PowerPoint 动作含义明确**，[MS-OI29500 §2.1.1395](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a65b76db-6abc-4989-8cd1-baa9a3500f6f) 说明 `ppaction://hlinksldjump` 通过 `r:id` 指向含目标幻灯片引用的关系，`ppaction://hlinkshowjump?jump=nextslide` 表示当前演示文稿的下一页。该条未说明指定页动作缺少有效 ID 时如何选取目标或提示修复。

**ECMA-376 第四版禁止幻灯片之间的显式关系，MS-OI29500 明确记录了 Office 的例外**。Part 1 §13.3.8 要求幻灯片位于包内，其允许的显式出向关系列出了 §15.3 的 `hyperlink`，未列出另一张幻灯片，并禁止指向清单以外的标准部件。§15.3 允许 `hyperlink` 使用内部或外部目标。[MS-OI29500 §2.1.20 b 项（Part 1 §13.3.8，Slide Part）](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/709d622f-c25e-488c-820d-e04e3be537c6)明确说明 Office 允许 Slide Part 显式关联另一 Slide Part。下述 PowerPoint 指定页动作写出的 `slide` 关系与该说明一致。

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

省略或置空 `r:id` 时，需按是否声明 `ppaction://hlinksldjump` 和实测版本区分结果。本组 16.115.3 的字符点击未声明该动作，下文 16.118.1 的指定页点击声明了该动作，结果还取决于源幻灯片的 `slide` 关系。

## PowerPoint for Mac 16.118.1（16.118.26121929，简体中文）实测

### 原生写出

在[两页演示文稿](../../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)的两份副本上，通过 AppleScript 分别设置第 1 页标题形状和副标题全文的鼠标点击动作。每份副本的两处动作相同。保存前读回的动作及子地址与设置值一致。保存后检查 `ppt/slides/slide1.xml` 中的 `p:cNvPr/a:hlinkClick` 和 `a:rPr/a:hlinkClick`，以及 `ppt/slides/_rels/slide1.xml.rels`。

| 对象模型设置 | 两处点击的原生写出 | 第 1 页的关系 |
| --- | --- | --- |
| `action type hyperlink action`，子地址 `257,2,Slide 2` | `r:id="rId2" action="ppaction://hlinksldjump"` | 共用一条 `rId2`，`Target="slide2.xml"`，省略 `TargetMode` |
| `action type next slide` | `r:id="" action="ppaction://hlinkshowjump?jump=nextslide"` | 仅有原有的版式关系 |

指定页的完整 `Type` 与 Part 4 §11.1.8 给出的 Transitional 幻灯片关系类型一致，为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide`。目标相对于源幻灯片解析为 `/ppt/slides/slide2.xml`。

### 边界输入读取与重存

用 Python 3.9.6 在同一母本上每份只加一处点击。形状组将 `a:hlinkClick` 插入标题的 `p:cNvPr`（`id="4"`）内，排在 `a:extLst` 之前。文字组将副标题改为独立文本框（去掉 `p:ph`，设 `p:cNvSpPr/@txBox="1"`），在 `Subtitle text` 片段的 `a:rPr` 内添加。各输入的幻灯片 XML 均通过 Part 4 `pml.xsd` 校验（lxml 6.1.1、libxml2 2.14.6）。

表中“指定页”和“下一页”沿用上表两种 `action`。指定页基线在第 1 页关系表增加唯一一条 `slide` 关系，`Id="rId11" Target="../slides/slide2.xml"`，省略 `TargetMode`。省略和空串分别制样。形状和文字两组结果相同。

| 动作 | 输入 `r:id` | 第 1 页的跳页关系 | 打开、对象模型读数与重存 |
| --- | --- | --- | --- |
| 指定页 | `rId11` | 基线 | 无提示，子地址以 `257,2,` 开头。重存为 `rId2`，目标缩写为 `slide2.xml` |
| 指定页 | 省略或空串 | 基线 | 无提示，读数及重存与 `rId11` 相同 |
| 指定页 | 省略或空串 | 仅将基线目标改为 `../slides/slide1.xml` | 无提示，子地址以 `256,1,` 开头。重存为 `rId2`，目标为 `slide1.xml` |
| 指定页 | 省略或空串 | 删除基线的 `rId11` 关系 | 提示修复 |
| 指定页 | 仅把点击的 ID 改为不存在的 `rId99` | 基线，仍有 `rId11` | 提示修复 |
| 指定页 | `rId11` | 仅将基线 `Type` 末段由 `slide` 改为 `hyperlink` | 提示修复 |
| 下一页 | 省略或空串 | 无 | 无提示，读为 `action type next slide`。重存为 `r:id=""`，未新增关系 |

所有无提示副本均读到 2 页，重存保留原动作字符串。无提示的指定页动作均读为 `action type hyperlink action`，重存的关系类型和模式与原生写出相同。提示修复的副本均出现打开脚本超时，逐一核对窗口路径和“PowerPoint 可尝试修复此演示文稿”提示后取消，文件与输入逐字节相同。

**需维护者确认的特殊行为**。上述指定页动作在 ID 缺省或为空且仅有一条 `slide` 关系时补出了引用。相同关系表中，非空悬空 ID 触发修复。此结果不能确定多条候选关系时的选择规则。

## 未实测范围

未激活链接。PowerPoint 多条候选幻灯片关系、关系所指部件缺失、接受修复后的输出、其他相对跳页动作均未实测。Windows、Web、Strict 原生输出、Excel 悬停和声音声明未实测。Excel 原生样张中的两个关系 ID 均非空，无法据此判断 Excel 如何处理省略或空的 `r:id`。
