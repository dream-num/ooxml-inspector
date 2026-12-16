# SpreadsheetML `<autoFilter>` 与 `<conditionalFormatting>` 规范与 Excel 实测记录

本文档记录 `xl/worksheets/sheet*.xml` 中自动筛选（`<autoFilter>` / `<filterColumn>` / `<sortState>`）与条件格式（`<conditionalFormatting>` / `<cfRule>`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/worksheet/links-filters-validation.xlsx`、`excel-native/styles/conditional-table-formats.xlsx`（均已脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、`<top10>` / `<customFilters>` / `<dynamicFilter>` / `<colorFilter>` / `<iconFilter>` / `<dateGroupItem>` / `<sortState>` 以及 `<colorScale>` / `<dataBar>` / `<iconSet>` 的真 Excel 写出。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.3.1.2（`autoFilter`，`CT_AutoFilter`）**：
  - 同时用于 `<worksheet>` 与 `<table>`；含可选属性 `ref`（`ST_Ref`）以及按序出现的 0 或多个 `<filterColumn>` 与至多 1 个 `<sortState>`。
  - `<filterColumn>`（§18.3.2.7）含必填 `colId`（`xsd:unsignedInt`，相对于筛选区左边界的 0-based 列偏移）及至多 1 个筛选定义（`<filters>`、`<top10>`、`<customFilters>`、`<dynamicFilter>`、`<colorFilter>`、`<iconFilter>` 六选一）。
  - `<sortState>`（§18.3.1.92）含必填 `ref`（`ST_Ref`）与 0–64 个 `<sortCondition>`。
- **ECMA-376 Part 1 §18.3.1.18（`conditionalFormatting`，`CT_ConditionalFormatting`）与 §18.3.1.10（`cfRule`，`CT_CfRule`）**：
  - `<worksheet>` 可包含 0 或多个 `<conditionalFormatting>` 块；每个块含可选属性 `pivot`、`sqref`（`ST_Sqref`）与至少 1 个 `<cfRule>`。
  - `<cfRule>` 含必填属性 `priority`（`xsd:int`）、12 个可选属性，以及按序出现的 0–3 个 `<formula>`（`ST_Formula` / `ST_Xstring`）与至多 1 个 `<colorScale>` / `<dataBar>` / `<iconSet>`。

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
1. 在 `excel-native/worksheet/links-filters-validation.xlsx` 中对 `A1:B4` 按第 1 列筛选 `"Alpha"` 后，Excel 写出：
   ```xml
   <autoFilter ref="A1:B4">
     <filterColumn colId="0">
       <filters><filter val="Alpha"/></filters>
     </filterColumn>
   </autoFilter>
   ```
   同时在 `<sheetPr>` 上写出 `filterMode="1"`，并在 `<sheetData>` 中对被筛选隐藏的行写出 `<row r="3" hidden="1">`。
2. 在 `excel-native/styles/conditional-table-formats.xlsx` 中对 `B2:B3` 添加 `> 10` 的条件格式后，Excel 写出：
   ```xml
   <conditionalFormatting sqref="B2:B3">
     <cfRule type="cellIs" dxfId="0" priority="1" stopIfTrue="1" operator="greaterThan">
       <formula>10</formula>
     </cfRule>
   </conditionalFormatting>
   ```
   其中 `dxfId="0"` 指向 `xl/styles.xml` 中 `<dxfs>` 的第 0 条差量样式。
