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

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[批注与汇总行表格样张](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)（作者名已脱敏为 `fixture`）中对 `A1` 与 `B2` 添加批注（`B2` 含换行）后，Excel 写出 `xl/comments1.xml`：

```xml
<comments>
  <authors><author>fixture</author></authors>
  <commentList>
    <comment ref="A1" authorId="0" shapeId="0">
      <text><r><rPr><b/><sz val="10"/><color rgb="FF000000"/><rFont val="Microsoft YaHei UI"/><charset val="134"/></rPr><t>Header note</t></r></text>
    </comment>
    <comment ref="B2" authorId="0" shapeId="0">
      <text><r><rPr><b/><sz val="10"/><color rgb="FF000000"/><rFont val="Microsoft YaHei UI"/><charset val="134"/></rPr><t>Line 1_x000D_Line 2</t></r></text>
    </comment>
  </commentList>
</comments>
```

- 批注正文采用富文本 `<r><rPr>...</rPr><t>...</t></r>` 封装，而非纯 `<t>`。
- 批注内的回车符 `\r` 按 `ST_Xstring` 规则转义为 `_x000D_`，经单趟 `ST_Xstring` 解码还原为 `Line 1\rLine 2`。
- 工作表 `.rels` 通过 `.../relationships/comments` 指向 `../comments1.xml`，工作表主 XML 不包含批注索引元素。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、`comment/@guid`、`<commentPr>`、多作者以及边界输入重存均未实测；Office 365 线程批注（`xl/threadedComments/` 扩展 Part）见[线程批注与人员目录](./threaded-comments.md)。
