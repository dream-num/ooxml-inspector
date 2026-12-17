# 工作表表格定义（`xl/tables/table*.xml`）

工作表通过 `<tableParts>` 与 `table` 关系按序引用 `xl/tables/table*.xml`。启用汇总行后，`table/@ref` 扩展包含汇总行并写出 `totalsRowCount="1"`，而表内 `<autoFilter>` 仍仅覆盖表头与数据行；表样式开关直接记录在 `<tableStyleInfo>` 中。

## 规范

- **ECMA-376 Part 1 §12.3.21（Table Definition Part）**：
  - 源端为 `worksheet` Part，由工作表内 `<tableParts><tablePart r:id="..."/></tableParts>` 按顺序引用。
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/table`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/table`
- **ECMA-376 Part 1 §18.5.1.2（`table`，`CT_Table`）**：
  - 必填属性：`id`（`xsd:unsignedInt`）、`displayName`（`ST_Xstring`）、`ref`（`ST_Ref`）。
  - 子元素按序为：可选 `<autoFilter>`、可选 `<sortState>`、必填 `<tableColumns>`（至少 1 个 `<tableColumn>`）、可选 `<tableStyleInfo>` 与可选 `<extLst>`。
- **ECMA-376 Part 1 §18.5.1.3（`tableColumn`）**：
  - 必填属性：`id`（`xsd:unsignedInt`）、`name`（`ST_Xstring`）。
  - 可选属性与子元素：`totalsRowFunction`、`totalsRowLabel`、`<calculatedColumnFormula>` 与 `<totalsRowFormula>`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

参考[批注与汇总行表格样张](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)与[条件与表格样式样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)。在 `comments-and-totals.xlsx` 中对 `A1:B3` 创建名为 `OrdersTable`、启用汇总行并应用 `TableStyleMedium9` 的表格后，Excel 写出 `xl/tables/table1.xml`：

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

- 启用汇总行后，`table/@ref` 扩展为包含汇总行的 `A1:B4`（`totalsRowCount="1"`），表内 `<autoFilter ref="A1:B3"/>` 仅覆盖表头与数据行（不含汇总行）。
- 首列汇总默认写出 `totalsRowLabel="Total"`，末列数值列写出 `totalsRowFunction="sum"`，对应工作表 `B4` 单元格写出 `<f>SUBTOTAL(109,OrdersTable[Price])</f>`。
- 表格样式应用信息直接写在 `<tableStyleInfo>`（如 `showRowStripes="1"`），不展开到 `styles.xml` 的 `<tableStyles>` 中。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、`<calculatedColumnFormula>`、`<totalsRowFormula>`、`<sortState>`、`tableType="xml"|"queryTable"` 与表级 `dxfId` 属性写出均未实测。
