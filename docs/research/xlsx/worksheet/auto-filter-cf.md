# 自动筛选与条件格式（`<autoFilter>` / `<conditionalFormatting>`）

自动筛选启用列过滤后，Excel 除在 `<autoFilter>` 内写出 `<filterColumn>` 外，还会在 `<sheetPr>` 标记 `filterMode="1"` 并在 `<sheetData>` 中对被筛掉的行写出 `hidden="1"`；条件格式规则通过 `<cfRule>` 的 `dxfId` 引用 `xl/styles.xml` 中 `<dxfs>` 的差量样式。

## 规范

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 附录 A.2 与 Part 4 的 `sml.xsd` 对以下三个扩展位置的规定一致。按 Part 1 §18.2.7、§18.2.10，`extLst` 可含零个或多个 `ext`，读取时应完整保留未处理的扩展。

- **ECMA-376 Part 1 §18.3.1.2（`autoFilter`，`CT_AutoFilter`）**：同时用于 `<worksheet>` 与 `<table>`；含可选属性 `ref`（`ST_Ref`），按序包含 0 或多个 `<filterColumn>` 与至多 1 个 `<sortState>`，末尾可有一个 `<extLst>`。
- **ECMA-376 Part 1 §18.3.2.7（`filterColumn`）**：含必填 `colId`（`xsd:unsignedInt`，相对于筛选区左边界的 0-based 列偏移）。`CT_FilterColumn` 的 `choice` 允许从 `filters`、`top10`、`customFilters`、`dynamicFilter`、`colorFilter`、`iconFilter` 和 `extLst` 中选至多一项。
- **ECMA-376 Part 1 §18.3.1.92（`sortState`）**：含必填 `ref`（`ST_Ref`）与 0–64 个 `<sortCondition>`。`CT_SortState` 在排序条件后还允许一个 `<extLst>`。
- **ECMA-376 Part 1 §18.3.1.18（`conditionalFormatting`，`CT_ConditionalFormatting`）与 §18.3.1.10（`cfRule`，`CT_CfRule`）**：`<worksheet>` 可包含 0 或多个 `<conditionalFormatting>` 块；每个块含可选属性 `pivot`、`sqref`（`ST_Sqref`）与至少 1 个 `<cfRule>`。`<cfRule>` 含必填属性 `priority`（`xsd:int`）、12 个可选属性，以及按序出现的 0–3 个 `<formula>`（`ST_Formula` / `ST_Xstring`）与至多 1 个 `<colorScale>` / `<dataBar>` / `<iconSet>`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[自动筛选与验证样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/links-filters-validation.xlsx)中对 `A1:B4` 按第 1 列筛选 `"Alpha"` 后，Excel 写出：

```xml
<autoFilter ref="A1:B4">
  <filterColumn colId="0">
    <filters><filter val="Alpha"/></filters>
  </filterColumn>
</autoFilter>
```

同时在 `<sheetPr>` 上写出 `filterMode="1"`，并在 `<sheetData>` 中对被筛选隐藏的行写出 `<row r="3" hidden="1">`。

在[条件格式与表格样式样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)中对 `B2:B3` 添加 `> 10` 的条件格式后，Excel 写出：

```xml
<conditionalFormatting sqref="B2:B3">
  <cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThan">
    <formula>10</formula>
  </cfRule>
</conditionalFormatting>
```

其中 `dxfId="0"` 指向 `xl/styles.xml` 中 `<dxfs>` 的第 0 条差量样式（差量样式与条件格式优先级实测见 [dxfs-table-styles.md](../styles/dxfs-table-styles.md)）。

### 工作表与表格分别保存筛选条件

[筛选与排序样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/filter-and-sort.xlsx)以[条件格式与表格样式样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)为母本。在表格 `A1:B3` 中按第二列降序排列并筛选大于 10 的值。在同一工作表的 `D1:E4` 启用自动筛选，按第二列降序排列并在第一列筛选 `A`。

| 文件 | Excel 写出的声明 |
| --- | --- |
| `xl/worksheets/sheet1.xml` | `autoFilter ref="D1:E4"` 的第 0 列含 `filter val="A"`。同级的 `sortState ref="D2:E4"` 含 `sortCondition descending="1" ref="E2"` |
| `xl/tables/table1.xml` | `autoFilter ref="A1:B3"` 的第 1 列含 `customFilter operator="greaterThan" val="10"`。未写出 `sortState` |

两处筛选和工作表排序均未写出扩展列表。脱敏后重开，B2 和 E2 的值分别为 20 和 4，工作表的 `filter mode` 为真。重存前后两个 XML 文件的字节完全相同。

### 边界输入读取与重存

- **工作表 `<autoFilter ref>` 绝对引用**：未入库第三方工作表样本中的 `<autoFilter ref="$A$1:$H$1517">` 及单变量最小探测 `<autoFilter ref="$A$1:$C$4"/>` 在同版本 Excel for Mac 中均**无修复弹窗打开**；单变量探测重存后规范化为去除 `$` 的 `<autoFilter ref="A1:C4" .../>`。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、除工作表 `<autoFilter ref>` 绝对引用外的边界输入读取与重存（含表格/自定义视图/透视表筛选的 `<autoFilter ref>`、排序与条件格式边界输入）、筛选与排序的 `extLst`、`<top10>` / `<dynamicFilter>` / `<colorFilter>` / `<iconFilter>` / `<dateGroupItem>` 以及 `<colorScale>` / `<dataBar>` / `<iconSet>` 的原生写出均未实测。
