# 超链接、数据验证与表格引用（`<hyperlinks>` / `<dataValidations>` / `<tableParts>`）

外部超链接通过 `r:id` 指向 `sheet*.xml.rels` 中的外部关系，工作簿内部跳转省略 `r:id` 而改用 `location` 与 `display`；数据验证在运算符等于默认值 `between` 时省略 `operator` 属性，并在 `<formula1>` 内保留列表字面串的外层双引号；工作表表格通过 `<tableParts>` 内的 `<tablePart r:id="..."/>` 关联独立表格 Part。

## 规范

- **ECMA-376 Part 1 §18.3.1.48（`hyperlinks`）与 §18.3.1.47（`hyperlink`，`CT_Hyperlink`）**：`<hyperlinks>` 至少包含 1 个 `<hyperlink>`（`minOccurs="1"`）；`<hyperlink>` 含必填属性 `ref`（`ST_Ref`）与可选属性 `r:id`、`location`、`tooltip`、`display`（后三者为 `ST_Xstring`）。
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

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、边界输入读取与重存、`dataValidations.disablePrompts` / `xWindow` / `yWindow`、`dataValidation.showDropDown`（规范中 `showDropDown="1"` 实际隐藏下拉箭头）、`imeMode` 以及非连续多区间 `sqref` 均未实测。
