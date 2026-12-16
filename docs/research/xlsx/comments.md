# SpreadsheetML Comments Part（`xl/comments*.xml`）规范与 Excel 实测记录

本文档记录 `xl/comments*.xml`（`<comments>`，`CT_Comments`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/tables/comments-and-totals.xlsx`（脱敏入库；作者名已脱敏为 `fixture`）
- **未实测范围**：Windows Excel、Excel for the Web、`comment/@guid`、`<commentPr>`、多作者以及 Office 365 线程批注（`xl/threadedComments/` 扩展 Part）。

---

## 1. Part 定位与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §12.3.3（Comments Part）**：
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/comments`
  - 源端为 `worksheet` Part；每张工作表至多包含 0 或 1 个 Comments Part。
- **ECMA-376 Part 1 §18.7.6（`comments`，`CT_Comments`）**：
  - `<sequence>` 按序包含必填 `<authors>`（1..1）、必填 `<commentList>`（1..1）与可选 `<extLst>`。
  - `<authors>` 包含 0 或多个 `<author>`（`ST_Xstring`）。
  - `<comment>`（§18.7.3）含必填属性 `ref`（`ST_Ref`）与 `authorId`（`xsd:unsignedInt`）、可选属性 `guid`（`ST_Guid`）与 `shapeId`（`xsd:unsignedInt`），以及必填子元素 `<text>`（`CT_Rst` 富文本，与 `<si>`/`<is>` 结构相同）和可选 `<commentPr>`。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/tables/comments-and-totals.xlsx` 中对 `A1` 与 `B2` 添加批注（`B2` 含换行）后，Excel 写出 `xl/comments1.xml`：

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

观察到的关键事实：
1. Excel 批注正文使用富文本 `<r><rPr>...</rPr><t>...</t></r>` 封装，而非纯 `<t>`。
2. 批注内的回车符 `\r` 以 `ST_Xstring` 规则转义为 `_x000D_`，经单趟 `decodeXstring` 还原为 `Line 1\rLine 2`。
3. 工作表 `.rels` 通过 `.../relationships/comments` 指向 `../comments1.xml`，且工作表主 XML 本身不包含批注索引元素。
