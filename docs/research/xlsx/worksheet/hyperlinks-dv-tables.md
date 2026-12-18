# 超链接、数据验证与表格引用（`<hyperlinks>` / `<dataValidations>` / `<tableParts>`）

工作表超链接的修订标识 `xr:uid` 和关系编号 `r:id` 可以独立变化。Excel 省略数据验证的默认运算符 `between`，保留列表字面串的外层双引号。工作表通过 `<tablePart r:id="..."/>` 引用独立的表格 Part。

## 规范

- **[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 第四版 Part 1 §18.3.1.48（`hyperlinks`）与 §18.3.1.47（`hyperlink`，`CT_Hyperlink`）**：`<hyperlinks>` 至少包含 1 个 `<hyperlink>`（`minOccurs="1"`）；`<hyperlink>` 含必填属性 `ref`（`ST_Ref`）与可选属性 `r:id`、`location`、`tooltip`、`display`（后三者为 `ST_Xstring`）。
  - `r:id` 指向工作表关系文件中的目标，`location` 表示目标内的位置。Strict 与 Transitional 的 `sml.xsd` 均未在 `CT_Hyperlink` 中声明 `uid`。
- [MS-XLSX §5.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a) 在 `http://schemas.microsoft.com/office/spreadsheetml/2014/revision` 命名空间中声明 `uid`，类型为 [`ST_Guid`](../revision-uids.md#规范)。该条未规定超链接复制时如何处理标识。以下 `hyperlink` 上的 `xr:uid` 及其变化来自实测。
- **ECMA-376 Part 1 §18.3.1.33（`dataValidations`）与 §18.3.1.32（`dataValidation`，`CT_DataValidation`）**：`<dataValidations>` 至少包含 1 个 `<dataValidation>`（`minOccurs="1"`），含可选属性 `disablePrompts`（`xsd:boolean`）、`xWindow`、`yWindow`、`count`（均为 `xsd:unsignedInt`）；`<dataValidation>` 含必填属性 `sqref`（`ST_Sqref`）、12 个可选属性及 `<sequence>` 子元素可选 `<formula1>`、`<formula2>`（类型 `ST_Formula` / `ST_Xstring`）。
- **ECMA-376 Part 1 §18.3.1.95（`tableParts`）与 §18.3.1.94（`tablePart`）**：`<tableParts>` 含可选属性 `count`（`xsd:unsignedInt`）与 0 或多个 `<tablePart r:id="..."/>`（`r:id` 为必填）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[超链接、筛选与数据验证样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/links-filters-validation.xlsx)的 `xl/worksheets/sheet1.xml` 中观察到：

```xml
<dataValidations count="2">
  <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Bad Choice" error="Must be Yes, No, or Maybe" promptTitle="Choice" prompt="Pick one" sqref="E1:E5">
    <formula1>"Yes,No,Maybe"</formula1>
  </dataValidation>
  <dataValidation type="whole" errorStyle="warning" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="F1:F5">
    <formula1>1</formula1>
    <formula2>100</formula2>
  </dataValidation>
</dataValidations>
<hyperlinks>
  <hyperlink ref="D1" r:id="rId1" tooltip="Open Docs" xr:uid="{9B291191-3D88-9C49-BAAA-F71A10B45071}"/>
  <hyperlink ref="D2" location="Main!A1" display="Jump A1" xr:uid="{A636C51A-ACE3-6B42-800E-C0C7D0049B4B}"/>
</hyperlinks>
```

在[条件格式与表格样式样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)中观察到：

```xml
<tableParts count="1"><tablePart r:id="rId1"/></tableParts>
```

- 外部超链接（`D1`）通过 `r:id="rId1"` 指向 `sheet1.xml.rels` 中的 `TargetMode="External"` 关系；工作簿内部跳转（`D2`）不写 `r:id`，直接写 `location="Main!A1"` 与 `display="Jump A1"`。
- `between` 运算符等于 XSD 默认值，Excel 写出 `type="whole"` 的区间验证时省略 `operator` 属性，同时写出 `<formula1>` 与 `<formula2>`。
- 列表验证的字面选项串在 `<formula1>` 内保留外层双引号（`"Yes,No,Maybe"`）。跨表数据验证（`x14:dataValidations`）另见 [x14-data-validations.md](./x14-data-validations.md)。

### 超链接的标识与关系编号

用 AppleScript 分别操作[母本](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/links-filters-validation.xlsx)的独立副本。直接保存、将 D1 的地址从 `https://example.com/docs` 改为 `https://example.com/help`、将 D2 的跳转位置从 `Main!A1` 改为 `Main!B2` 三次实验中，两个标识均未改变。两次修改后，Excel 对象模型读回的目标与关系文件或 `location` 中的新值一致。

将 D1:D2 复制到 H1:H2，再从复制件中删除 D1 的超链接。下表列出两份文件中 `xr:uid` 的首组和各自的 `r:id`。

| 单元格 | [复制后](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/copied-hyperlinks.xlsx) | [删除 D1 的链接后](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/hyperlink-renumbered.xlsx) |
| --- | --- | --- |
| D1 | `9B291191`，`rId1` | 无链接 |
| D2 | `A636C51A`，省略 | `A636C51A`，省略 |
| H1 | `0C1D4858`，`rId2` | `0C1D4858`，`rId1` |
| H2 | `134ACE0C`，省略 | `134ACE0C`，省略 |

两份文件中 H1 的完整标识相同，关系目标均为 `https://example.com/docs`。H2 的 `location` 均为 `Main!A1`。脱敏后分别重存，两份文件各自的工作表 XML 和关系文件均与重存前逐字节相同。

### 边界输入读取与重存

分别删除母本中 D1 或 D2 的 `xr:uid`，用 Excel 打开并保存。两次均只补写被删除的标识，D1 获得 `{00000000-0004-0000-0000-000000000000}`，D2 获得 `{00000000-0004-0000-0000-000001000000}`。原有链接目标保持不变。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、跨工作簿复制超链接、非法超链接标识的重存、数据验证的边界输入重存、`dataValidations.disablePrompts` / `xWindow` / `yWindow`、`dataValidation.showDropDown`（规范中 `showDropDown="1"` 实际隐藏下拉箭头）、`imeMode` 以及非连续多区间 `sqref` 均未实测。
