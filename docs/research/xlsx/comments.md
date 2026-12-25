# 传统批注（`xl/comments*.xml`）

工作表传统批注通过工作表 `.rels` 的 `comments` 关系挂载到 `xl/comments*.xml`，工作表主 XML 不包含批注索引。Excel 原生写出时将批注正文封装在富文本 `<r><rPr>...</rPr><t>...</t></r>` 中，并将正文内的回车符 `\r` 按 `ST_Xstring` 规则转义为 `_x000D_`。

## 规范

- **ECMA-376 Part 1 §12.3.3（Comments Part）**：
  - 源端为 `worksheet` Part；每张工作表最多包含 0 或 1 个 Comments Part。
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/comments`
- **ECMA-376 Part 1 §18.7.6（`comments`，`CT_Comments`）**：
  - `<sequence>` 按序包含必填 `<authors>`（`1..1`）、必填 `<commentList>`（`1..1`）与可选 `<extLst>`。
  - `<authors>` 包含 0 或多个 `<author>`（`ST_Xstring`）。
- **ECMA-376 Part 1 §18.7.3（`comment`）**：
  - 必填属性：`ref`（`ST_Ref`）、`authorId`（`xsd:unsignedInt`）。
  - 可选属性：`guid`（`ST_Guid`）、`shapeId`（`xsd:unsignedInt`）。
  - 子元素：必填 `<text>`（`CT_Rst` 富文本，与 `<si>`、`<is>` 结构相同）与可选 `<commentPr>`。
- [MS-XLSX §2.5.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90) 与 [§5.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a) 在 2014 修订命名空间中定义了 `xr:uid` 属性，类型为 [`ST_Guid`](./revision-uids.md#规范)。`CT_Comment` 及上述 MS-XLSX 条款均未说明 `<comment>` 上的 `xr:uid` 用法与唯一性（规范未说明），下文来自 Excel 样张观察。

### VML Drawing

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 4 §8.1 规定工作表通过显式 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing` 关系指向传统绘图部件。根元素为无命名空间的 `xml`。

- §19.1.2.19 与 `vml-main.xsd` 中的 `v:shape` 允许省略 `id` 和 `style`。形状命名空间为 `urn:schemas-microsoft-com:vml`，工作表对象数据使用 `urn:schemas-microsoft-com:office:excel`。
- §19.4.2.12、§19.4.3.2 和 `vml-spreadsheetDrawing.xsd` 规定 `ClientData@ObjectType` 必填，传统批注取 `Note`。子元素以可重复的 choice 排列。§19.4.2.15、§19.4.2.50 的列、行从 0 开始，XSD 类型为 `integer`。
- §19.4.2.3 描述的 `Anchor` 由左、上、右、下边界各自的索引与偏移共八项组成，以逗号分隔。XSD 类型为 `string`。§19.4.2.42、§19.4.2.59、§19.4.2.65 的 `MoveWithCells`、`SizeWithCells`、`Visible` 均使用 `ST_TrueFalseBlank`，允许空串、`t`、`f`、`true`、`false`、`True` 和 `False`。其中 `Visible` 省略与空元素的含义分别是隐藏和可见。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[批注与汇总行表格样张](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)（作者名已脱敏为 `fixture`）中对 `A1` 与 `B2` 添加批注（`B2` 含换行）后，Excel 写出 `xl/comments1.xml`：

```xml
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
          mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">
  <authors><author>fixture</author></authors>
  <commentList>
    <comment ref="A1" authorId="0" shapeId="0" xr:uid="{94EB0250-1D35-9349-811D-E0107E86A381}">
      <text><r><rPr><b/><sz val="10"/><color rgb="FF000000"/><rFont val="Microsoft YaHei UI"/><charset val="134"/></rPr><t>Header note</t></r></text>
    </comment>
    <comment ref="B2" authorId="0" shapeId="0" xr:uid="{ACFD5C56-5C85-5644-8926-E0E9142062C9}">
      <text><r><rPr><b/><sz val="10"/><color rgb="FF000000"/><rFont val="Microsoft YaHei UI"/><charset val="134"/></rPr><t>Line 1_x000D_Line 2</t></r></text>
    </comment>
  </commentList>
</comments>
```

- 两条批注都省略了 `guid`，均写出 `shapeId="0"`，各自的 `xr:uid` 不同。
- 批注正文采用富文本 `<r><rPr>...</rPr><t>...</t></r>` 封装，而非纯 `<t>`。
- 批注内的回车符 `\r` 按 `ST_Xstring` 规则转义为 `_x000D_`，经单趟 `ST_Xstring` 解码还原为 `Line 1\rLine 2`。
- 工作表 `.rels` 通过 `.../relationships/comments` 指向 `../comments1.xml`，工作表主 XML 不包含批注索引元素。

### 线程批注重存后的传统批注

[线程批注重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/threaded-comments.xlsx)的 `xl/comments1.xml` 中，A1 和 B2 的 `xr:uid` 分别为 `{00000000-0006-0000-0000-000001000000}` 和 `{00000000-0006-0000-0000-000002000000}`。两者均与对应的[根线程批注 ID](./threaded-comments.md) 不同，后者出现在传统批注的 `<author>tc={…}</author>` 中。

### 传统批注框

[原生批注样张](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)的 A1、B2 在正文中均写出 `shapeId="0"`，工作表另以 `legacyDrawing` 引用 VML。两个 `v:shape` 的 ID 分别为 `_x0000_s1025` 和 `_x0000_s1026`，批注行列分别为 (0, 0) 和 (1, 1)。

在三个独立副本上用 AppleScript 读取 A1 批注的可见性和形状尺寸，再保存并解包。原件和只删除首个 `x:Anchor` 的副本均读到隐藏、宽 124 pt、高 76 pt。两份重存件的首个锚点均为 `1, 15, 0, 2, 3, 9, 4, 14`。第三份将 A1 批注设为可见，读回为真，保存后新增空元素 `<x:Visible/>`。没有测试畸形锚点、重复项或超大行列的打开行为。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、`comment/@guid`、`comment/@xr:uid`（缺失、重复、词法非法及编辑/复制重存行为）、`<commentPr>`、多作者以及批注正文的边界输入重存均未实测；Office 365 线程批注（`xl/threadedComments/` 扩展 Part）见[线程批注与人员目录](./threaded-comments.md)。
