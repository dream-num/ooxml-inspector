# SpreadsheetML Table Part（`xl/tables/table*.xml`）规范与 Excel 实测记录

本文档记录 `xl/tables/table*.xml`（`<table>`，`CT_Table`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/tables/comments-and-totals.xlsx`、`excel-native/styles/conditional-table-formats.xlsx`（均已脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、`<calculatedColumnFormula>` / `<totalsRowFormula>` / `<sortState>` / `tableType="xml"|"queryTable"` 与表级 `dxfId` 属性写出。

---

## 1. Part 定位与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §12.3.21（Table Definition Part）**：
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/table`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/table`
  - 源端为 `worksheet` Part，由工作表内 `<tableParts><tablePart r:id="..."/></tableParts>` 按顺序引用。
- **ECMA-376 Part 1 §18.5.1.2（`table`，`CT_Table`）**：
  - 必填属性：`id`（`xsd:unsignedInt`）、`displayName`（`ST_Xstring`）、`ref`（`ST_Ref`）。
  - 子序列依次为可选 `<autoFilter>`、可选 `<sortState>`、**必填** `<tableColumns>`（至少 1 个 `<tableColumn>`）、可选 `<tableStyleInfo>` 与可选 `<extLst>`。
  - `<tableColumn>`（§18.5.1.3）含必填 `id`（`xsd:unsignedInt`）与 `name`（`ST_Xstring`），以及可选 `totalsRowFunction`、`totalsRowLabel`、`<calculatedColumnFormula>` 与 `<totalsRowFormula>`。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/tables/comments-and-totals.xlsx` 中对 `A1:B3` 创建名为 `OrdersTable`、启用汇总行并应用 `TableStyleMedium9` 的表格后，Excel 写出 `xl/tables/table1.xml`：

```xml
<table id="1" name="OrdersTable" displayName="OrdersTable" ref="A1:B4" totalsRowCount="1">
  <autoFilter ref="A1:B3"/>
  <tableColumns count="2">
    <tableColumn id="1" name="Product" totalsRowLabel="Total"/>
    <tableColumn id="2" name="Price" totalsRowFunction="sum"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>
```

观察到的关键事实：
1. 启用汇总行后，`table/@ref` 扩展为包含汇总行的 `A1:B4`（`totalsRowCount="1"`），而表内 `<autoFilter ref="A1:B3"/>` 仅覆盖表头与数据行（不含汇总行）。
2. 首列汇总默认写出 `totalsRowLabel="Total"`，末列数值列写出 `totalsRowFunction="sum"`，对应工作表 `B4` 单元格写出 `<f>SUBTOTAL(109,OrdersTable[Price])</f>`。
3. 表格样式应用信息直接写在 `<tableStyleInfo>`（`showRowStripes="1"` 等），而非展开到 `styles.xml` 的 `<tableStyles>` 中。
