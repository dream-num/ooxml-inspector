# 自动筛选与条件格式（`<autoFilter>` / `<conditionalFormatting>`）

Excel for Mac 重存条件格式时会去掉 `sqref` 中列名或行号前的 `$`，但对 `A1$:A$5` 会静默删除整个条件格式块。

工作表的 `sortState/@ref` 使用整行或整列简写时，Excel for Mac 可静默展开为矩形区域。同样的整行简写用于 `sortCondition/@ref` 会触发修复提示。

自动筛选启用列过滤后，Excel 除在 `<autoFilter>` 内写出 `<filterColumn>` 外，还会在 `<sheetPr>` 标记 `filterMode="1"` 并在 `<sheetData>` 中对被筛掉的行写出 `hidden="1"`；条件格式规则通过 `<cfRule>` 的 `dxfId` 引用 `xl/styles.xml` 中 `<dxfs>` 的差量样式。

## 规范

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 附录 A.2 与 Part 4 的 `sml.xsd` 对以下三个扩展位置的规定一致。按 Part 1 §18.2.7、§18.2.10，`extLst` 可含零个或多个 `ext`，读取时应完整保留未处理的扩展。

- **ECMA-376 Part 1 §18.3.1.2（`autoFilter`，`CT_AutoFilter`）**：同时用于 `<worksheet>` 与 `<table>`；含可选属性 `ref`（`ST_Ref`），按序包含 0 或多个 `<filterColumn>` 与至多 1 个 `<sortState>`，末尾可有一个 `<extLst>`。
- **ECMA-376 Part 1 §18.3.2.7（`filterColumn`）**：含必填 `colId`（`xsd:unsignedInt`，相对于筛选区左边界的 0-based 列偏移）。`CT_FilterColumn` 的 `choice` 允许从 `filters`、`top10`、`customFilters`、`dynamicFilter`、`colorFilter`、`iconFilter` 和 `extLst` 中选至多一项。
- **ECMA-376 Part 1 §18.3.1.92（`sortState`）**：含必填 `ref`（`ST_Ref`）与 0–64 个 `<sortCondition>`。`CT_SortState` 在排序条件后还允许一个 `<extLst>`。
- **§18.3.1.91、§18.3.1.92 与 §18.18.62**：`CT_SortCondition` 和 `CT_SortState` 的 `ref` 均为必填的 `ST_Ref`。正文描述单元格或区域，未明确限定端点语法。Strict 与 Transitional 的 `sml.xsd` 均仅以 `xsd:string` 为基类型，无模式限制。[MS-OI29500 §2.1.1090](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fe7f7a7d-5ec7-41f8-8631-3ac7884f0883) 将区域限定为单格或以冒号连接的左上、右下两个单元格引用。`3:5` 和 `A:C` 均不符合该语法，但符合 XSD 字符串类型。
- **ECMA-376 Part 1 §18.3.1.18（`conditionalFormatting`，`CT_ConditionalFormatting`）与 §18.3.1.10（`cfRule`，`CT_CfRule`）**：`<worksheet>` 可包含 0 或多个 `<conditionalFormatting>` 块；每个块含可选属性 `pivot`、`sqref`（`ST_Sqref`）与至少 1 个 `<cfRule>`。`<cfRule>` 含必填属性 `priority`（`xsd:int`）、12 个可选属性，以及按序出现的 0–3 个 `<formula>`（`ST_Formula` / `ST_Xstring`）与至多 1 个 `<colorScale>` / `<dataBar>` / `<iconSet>`。
- **条件格式区域列表**：Strict 与 Transitional 的 `sml.xsd` 将 `ST_Sqref` 定义为 `ST_Ref` 列表。上述 §18.18.62 的字符串类型本身不限制 `$` 的位置，无法据此区分下列三种输入。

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

### 条件格式区域的绝对标记

用 openpyxl 3.1.3 创建单工作表 Transitional 工作簿，A1 写入 11，在 A1:A5 添加大于 10 时填充红色的规则。分别在三个独立副本的 `xl/worksheets/sheet1.xml` 中只改 `conditionalFormatting/@sqref`，依次打开、保存并对比同一工作表。

| 输入 `sqref` | 打开 | 重存 XML |
| --- | --- | --- |
| `A$1:A$1048576` | 无修复提示 | `<conditionalFormatting sqref="A1:A1048576">` |
| `$A$1:$B$5 C$2:$D$4` | 无修复提示 | `<conditionalFormatting sqref="A1:B5 C2:D4">` |
| `A1$:A$5` | 无修复提示 | 整个 `conditionalFormatting` 块消失 |

前两份重存后的子元素均为 `<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>10</formula></cfRule>`。第三份虽可打开，但未保留规则。

### 工作表排序区域简写

用 openpyxl 3.1.3 创建单工作表 Transitional 工作簿，A1:A5 依次写入整数 1 至 5。在独立副本的 `xl/worksheets/sheet1.xml` 中紧接 `sheetData` 插入 `<sortState ref="区域"><sortCondition ref="条件"/></sortState>`，逐份打开并比较重存 XML。无提示的四份均读到一个普通工作表。

| 输入区域 | 输入条件 | 打开 | 重存区域 | 重存条件 |
| --- | --- | --- | --- | --- |
| `3:5` | `A3:A5` | 无修复提示 | `A3:XFD5` | `A3:A5` |
| `3:3` | `A3:A3` | 无修复提示 | `A3:XFD3` | `A3` |
| `A:C` | `A1:A5` | 无修复提示 | `A1:C1048576` | `A1:A5` |
| `5:3` | `A3:A5` | 无修复提示，端点调序 | `A3:XFD5` | `A3:A5` |
| `0:5` | `A3:A5` | 提示修复 | 未保存 | 未保存 |
| `3:1048577` | `A3:A5` | 提示修复 | 未保存 | 未保存 |
| `A3:XFD5` | `3:5` | 提示修复 | 未保存 | 未保存 |

三次提示均为「发现“文件名”中的部分内容有问题。是否让我们尽量尝试恢复? 如果您信任此工作簿的源，请单击“是”。」，均选择「否(N)」。倒序端点的静默调序与实施说明的端点顺序要求有差异。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、除上述工作表自动筛选、排序和条件格式区域探测外的边界输入读取与重存（含表格/自定义视图/透视表筛选的 `<autoFilter ref>`、表格及查询表排序、排序条件整列简写与其他条件格式边界输入）、筛选与排序的 `extLst`、`<top10>` / `<dynamicFilter>` / `<colorFilter>` / `<iconFilter>` / `<dateGroupItem>` 以及 `<colorScale>` / `<dataBar>` / `<iconSet>` 的原生写出均未实测。条件格式区域探测未实测界面着色。
