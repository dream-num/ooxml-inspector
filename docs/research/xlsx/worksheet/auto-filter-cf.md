# 自动筛选与条件格式（`<autoFilter>` / `<conditionalFormatting>`）

自动筛选启用列过滤后，Excel 除在 `<autoFilter>` 内写出 `<filterColumn>` 外，还会在 `<sheetPr>` 标记 `filterMode="1"` 并在 `<sheetData>` 中对被筛掉的行写出 `hidden="1"`；条件格式规则通过 `<cfRule>` 的 `dxfId` 引用 `xl/styles.xml` 中 `<dxfs>` 的差量样式。

## 规范

- **ECMA-376 Part 1 §18.3.1.2（`autoFilter`，`CT_AutoFilter`）**：同时用于 `<worksheet>` 与 `<table>`；含可选属性 `ref`（`ST_Ref`），按序包含 0 或多个 `<filterColumn>` 与至多 1 个 `<sortState>`。
- **ECMA-376 Part 1 §18.3.2.7（`filterColumn`）**：含必填 `colId`（`xsd:unsignedInt`，相对于筛选区左边界的 0-based 列偏移）及至多 1 个筛选定义（`<filters>`、`<top10>`、`<customFilters>`、`<dynamicFilter>`、`<colorFilter>`、`<iconFilter>` 六选一）。
- **ECMA-376 Part 1 §18.3.1.92（`sortState`）**：含必填 `ref`（`ST_Ref`）与 0–64 个 `<sortCondition>`。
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

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、边界输入读取与重存、`<top10>` / `<customFilters>` / `<dynamicFilter>` / `<colorFilter>` / `<iconFilter>` / `<dateGroupItem>` / `<sortState>` 以及 `<colorScale>` / `<dataBar>` / `<iconSet>` 的原生写出均未实测。
