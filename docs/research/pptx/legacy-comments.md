# 传统批注与作者

Apache POI 的公开样张把两页的批注分在两个部件中，作者表由演示文稿主部件单独引用。两条批注的作者编号相同，时间保留毫秒且没有时区。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §13.3.1–2、§19.4.1–6 以及 Part 1 和 Part 4 的 `pml.xsd` 定义了两种隐式包内关系。主部件最多关联一份 `commentAuthors`，有批注的幻灯片通过 `comments` 关联该页的批注部件。关系类型前缀为 Strict 的 `http://purl.oclc.org/ooxml/officeDocument/relationships/` 或 Transitional 的 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/`，与[现代批注](modern-comments.md)的显式引用不同。

- `p:cmAuthorLst` 含零到多个 `p:cmAuthor`。必填的 `id`、`lastIdx`、`clrIdx` 为无符号 32 位整数，`name`、`initials` 为必填字符串。末尾允许一个普通 `p:extLst`。
- `p:cmLst` 含零到多个 `p:cm`。必填的 `authorId`、`idx` 都是无符号 32 位整数，正文要求二者组合唯一。`dt` 可省略，类型为 `xsd:dateTime`。
- 每条批注依次包含必填的 `p:pos` 和 `p:text`，最后可有一个带可选布尔属性 `mod` 的 `p:extLst`，`mod` 默认值为 `false`。`pos` 使用 `CT_Point2D`，必填的 `x`、`y` 各为 EMU 整数或带单位的度量值。`text` 是字符串，允许空串。

## 公开文件检查

[Apache POI 的 45545_Comment.pptx](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/45545_Comment.pptx) 使用 Transitional 命名空间。检查 `ppt/_rels/presentation.xml.rels` 和各页关系表，再以 lxml 6.1.1 和 libxml2 2.14.6 按 Part 4 的 `pml.xsd` 校验下列三个部件，均通过。

| 部件 | 声明 |
| --- | --- |
| `ppt/commentAuthors.xml` | 一位作者，`id="0"`、`lastIdx="2"`、`clrIdx="0"` |
| `ppt/comments/comment1.xml` | 第 1 页，作者 0，索引 1，位置 (3472, 1558)，时间 `2007-10-23T09:14:49.723` |
| `ppt/comments/comment2.xml` | 第 2 页，作者 0，索引 2，位置 (2718, 1679)，时间 `2007-10-23T09:17:10.968` |

## 未实测范围

仅检查公开文件的 ZIP 和 XML，未确认生成软件版本。PowerPoint 打开其他测试副本时超时，无法访问窗口确认状态。未实测原生写出、重存、Strict 输出或新旧批注的界面显示。
