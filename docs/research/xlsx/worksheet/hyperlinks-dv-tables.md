# 超链接、数据验证与表格引用（`<hyperlinks>` / `<dataValidations>` / `<tableParts>`）

外部超链接通过 `r:id` 引用关系，工作簿内部跳转可用 `location` 与 `display`。Excel 分别记录标准和 x14 数据验证的条数，一条规则可覆盖多个不连续区域。工作表通过 `<tablePart r:id="..."/>` 引用独立的表格 Part。

## 规范

- **ECMA-376 Part 1 §18.3.1.48（`hyperlinks`）与 §18.3.1.47（`hyperlink`，`CT_Hyperlink`）**：`<hyperlinks>` 至少包含 1 个 `<hyperlink>`（`minOccurs="1"`）；`<hyperlink>` 含必填属性 `ref`（`ST_Ref`）与可选属性 `r:id`、`location`、`tooltip`、`display`（后三者为 `ST_Xstring`）。
- **[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 第四版 Part 1 §18.3.1.33（`dataValidations`）与 §18.3.1.32（`dataValidation`，`CT_DataValidation`）**：`<dataValidations>` 至少包含 1 个 `<dataValidation>`（`minOccurs="1"`），含可选属性 `disablePrompts`（`xsd:boolean`）、`xWindow`、`yWindow`、`count`（均为 `xsd:unsignedInt`）；`<dataValidation>` 含必填属性 `sqref`（`ST_Sqref`）、12 个可选属性及 `<sequence>` 子元素可选 `<formula1>`、`<formula2>`（类型 `ST_Formula` / `ST_Xstring`）。
  - `count` 表示预期的数据验证条数。Strict 与 Transitional 的 `sml.xsd` 均未给 `count` 指定默认值，也未在标准 `CT_DataValidation` 中声明 `uid`。
- [MS-XLSX §2.5.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90) 和 [§5.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a) 将 `http://schemas.microsoft.com/office/spreadsheetml/2014/revision` 中的 `uid` 定义为 [`ST_Guid`](../revision-uids.md#规范)。[x14 数据验证](./x14-data-validations.md#规范)显式引用该属性。下文中标准规则携带 `xr:uid` 及编辑时标识的变化来自实测。
- **ECMA-376 Part 1 §18.3.1.95（`tableParts`）与 §18.3.1.94（`tablePart`）**：`<tableParts>` 含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<tablePart r:id="..."/>`（`r:id` 为必填）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[超链接、筛选与数据验证样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/links-filters-validation.xlsx)的 `xl/worksheets/sheet1.xml` 中观察到：

```xml
<dataValidations count="2">
  <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Bad Choice" error="Must be Yes, No, or Maybe" promptTitle="Choice" prompt="Pick one" sqref="E1:E5" xr:uid="{8EB07C95-97D9-8A44-83FA-4B1EE694F32F}">
    <formula1>"Yes,No,Maybe"</formula1>
  </dataValidation>
  <dataValidation type="whole" errorStyle="warning" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="F1:F5" xr:uid="{BC5A2780-F776-804E-91EA-FD5FC2611063}">
    <formula1>1</formula1>
    <formula2>100</formula2>
  </dataValidation>
</dataValidations>
<hyperlinks>
  <hyperlink ref="D1" r:id="rId1" tooltip="Open Docs"/>
  <hyperlink ref="D2" location="Main!A1" display="Jump A1"/>
</hyperlinks>
```

在[条件格式与表格样式样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)中观察到：

```xml
<tableParts count="1"><tablePart r:id="rId1"/></tableParts>
```

- 外部超链接（`D1`）通过 `r:id="rId1"` 指向 `sheet1.xml.rels` 中的 `TargetMode="External"` 关系；工作簿内部跳转（`D2`）不写 `r:id`，直接写 `location="Main!A1"` 与 `display="Jump A1"`。
- `between` 运算符等于 XSD 默认值，Excel 写出 `type="whole"` 的区间验证时省略 `operator` 属性，同时写出 `<formula1>` 与 `<formula2>`。
- 列表验证的字面选项串在 `<formula1>` 内保留外层双引号（`"Yes,No,Maybe"`）。跨表数据验证（`x14:dataValidations`）另见 [x14-data-validations.md](./x14-data-validations.md)。

### 数据验证的标识与计数

在[跨表验证母本](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx)的 `Entry` 表中，A2:A4 为固定列表，B2:B4 为跨表列表，C2:C4 为跨表整数区间。每次用 AppleScript 编辑一份独立副本，读取验证对象再保存。表中的两列计数取自 `xl/worksheets/sheet2.xml` 中两个容器各自的 `count`。

| 改动及对象模型读数 | 标准 | x14 | 保存后的规则 |
| --- | --- | --- | --- |
| 直接重存，A2 至 A4 的 `formula1` 均为 `Yes,No` | 1 | 2 | 三条规则的标识均未改变 |
| [仅给 A3 设置提示标题](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/split-validation.xlsx)，读回 `Choice` | 2 | 2 | `sqref="A2 A4"` 的一条规则保留原标识，A3 单独获得新标识 |
| 仅把 A3 的列表改为 `Red,Blue`，A2 和 A4 仍为 `Yes,No` | 2 | 2 | 同样拆出 A3，A2 和 A4 共用原标识 |
| 把 A2:A4 的列表来源改为 `='Source Data'!$A$1:$A$3` | 容器省略 | 3 | A2:A4 移入 x14，保留原标识 |
| [把 B2:B4 改为固定列表](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/validation-local-list.xlsx)，B2 读回 `Yes,No` | 2 | 1 | B2:B4 移入标准容器，保留原标识。x14 只剩 C2:C4 |

### 边界输入读取与重存

分别修改母本中标准数据验证的一处声明，用 Excel 打开副本并保存。

- 删除 `count` 或将其改为 `3`，两份输出都写回 `1`。标准和 x14 验证子树均与直接重存结果相同。
- 仅删除 A2:A4 上的 `xr:uid`，Excel 写出 `{00000000-0002-0000-0100-000000000000}`。两条 x14 规则的标识不变。

## 未实测范围

Windows Excel、Excel for the Web、Strict 原生写出、非法标识的重存、`dataValidations.disablePrompts` / `xWindow` / `yWindow`、`dataValidation.showDropDown`（规范中 `showDropDown="1"` 实际隐藏下拉箭头）、`imeMode` 均未实测。
