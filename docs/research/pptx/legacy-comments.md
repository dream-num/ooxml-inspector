# 传统批注与作者

传统批注的 `authorId` 引用演示文稿作者表中的 `id`。PowerPoint for Mac 能无提示重存作者匹配的批注，但在作者编号未命中、作者表为空或整个作者表缺失时均提示修复。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §13.3.1–2、§19.4.1–6、Part 4 §11.1.1–2 以及两版 `pml.xsd` 定义了两种隐式包内关系。主部件最多关联一份 `commentAuthors`，有批注的幻灯片通过 `comments` 关联该页的批注部件。关系类型前缀为 Strict 的 `http://purl.oclc.org/ooxml/officeDocument/relationships/` 或 Transitional 的 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/`，与[现代批注](modern-comments.md)的显式引用不同。

- `p:cmAuthorLst` 含零到多个 `p:cmAuthor`。必填的 `id`、`lastIdx`、`clrIdx` 为无符号 32 位整数，`name`、`initials` 为必填字符串。每个 `p:cmAuthor` 末尾允许一个普通 `p:extLst`。
- `p:cmLst` 含零到多个 `p:cm`。必填的 `authorId`、`idx` 都是无符号 32 位整数，正文要求二者组合唯一。`dt` 可省略，类型为 `xsd:dateTime`。
- 每条批注依次包含必填的 `p:pos` 和 `p:text`，最后可有一个带可选布尔属性 `mod` 的 `p:extLst`，`mod` 默认值为 `false`。`pos` 使用 `CT_Point2D`，必填的 `x`、`y` 各为 EMU 整数或带单位的度量值。`text` 是字符串，允许空串。

**规范明确要求批注按编号引用作者**（§19.4.1、§19.4.3）。两版 XSD 的 `CT_CommentAuthorList` 均允许空表，`CT_Comment` 对 `authorId` 只规定必填性与数值类型，无法验证跨部件引用。上述条款未规定引用失败时的修复流程。

## 公开文件检查

[Apache POI 的 45545_Comment.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/45545_Comment.pptx) 使用 Transitional 命名空间。检查 `ppt/_rels/presentation.xml.rels` 和各页关系表，再以 lxml 6.1.1 和 libxml2 2.14.6 按 Part 4 的 `pml.xsd` 校验下列三个部件，均通过。

| 部件 | 声明 |
| --- | --- |
| `ppt/commentAuthors.xml` | 一位作者，`id="0"`、`lastIdx="2"`、`clrIdx="0"` |
| `ppt/comments/comment1.xml` | 第 1 页，作者 0，索引 1，位置 (3472, 1558)，时间 `2007-10-23T09:14:49.723` |
| `ppt/comments/comment2.xml` | 第 2 页，作者 0，索引 2，位置 (2718, 1679)，时间 `2007-10-23T09:17:10.968` |

## PowerPoint for Mac 16.118.1（16.118.26121929，简体中文）实测

### 边界输入读取与重存

用 Python 3.9.6 在[两页演示文稿](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)的独立副本中加入以下 Transitional 声明。在 `[Content_Types].xml` 中按 §13.3.1–2 为两个新增部件分别添加 `Override`。

| 关系来源与编号 | 关系类型末段与相对目标 | 目标内容 |
| --- | --- | --- |
| `ppt/_rels/presentation.xml.rels` 的 `rId12` | `commentAuthors` → `commentAuthors.xml` | `p:cmAuthorLst` 仅含 `<p:cmAuthor id="0" name="Test Author" initials="TA" lastIdx="1" clrIdx="0"/>` |
| `ppt/slides/_rels/slide1.xml.rels` 的 `rId11` | `comments` → `../comments/comment1.xml` | `p:cmLst` 仅含 `<p:cm authorId="0" dt="2020-01-02T03:04:05.123" idx="1"><p:pos x="3472" y="1558"/><p:text>Sample note</p:text></p:cm>` |

保持批注及其关系不变。各副本中存在的批注与作者部件均通过上文相同版本的 lxml、libxml2 和 Part 4 `pml.xsd` 校验。

| 作者表相对基线的改动 | 打开与重存结果 |
| --- | --- |
| 无，`id="0"` 与 `authorId="0"` 匹配 | 无提示打开，对象模型返回 2 页。重存后作者与批注的元素、属性值、文本及两个内容类型不变。作者关系改为 `rId4`，批注关系改为 `rId2`，类型和目标不变 |
| 仅把唯一作者的 `id` 改为 `1` | 提示修复，取消 |
| 仅删除作者条目，保留空的 `p:cmAuthorLst` | 提示修复，取消 |
| 删除作者部件、对应的 `commentAuthors` 关系及 `Override` | 提示修复，取消 |

以上三例的打开脚本均报超时。逐一核对窗口中的副本路径和“PowerPoint 可尝试修复此演示文稿”提示后选择“取消”。三份副本均与输入逐字节相同，未生成重存件。

## 未实测范围

Apache POI 公开文件仅检查 ZIP 和 XML，未确认生成软件版本。未实测传统批注的原生创建、重复作者编号、接受修复后的结果、新旧批注混用、Strict 输出或其他平台。上述缺失作者的实测仅覆盖传统批注，现代批注的作者表另见[现代批注作者](authors.md)。
