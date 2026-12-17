# 定义名称（`<definedNames>`）

工作簿级与工作表级定义名称统一保存在 `xl/workbook.xml` 的 `<definedNames>` 中，正文为不含前导 `=` 的公式或引用表达式。工作表级局部名称的 `localSheetId` 指向 `<sheets>` 列表中的 0-based 位置索引，而非 `sheetId`；无定义名称的工作簿直接省略 `<definedNames>`。

## 规范

- **ECMA-376 Part 1 §18.2.6（`definedNames`，`CT_DefinedNames`）**：`<workbook>` 的可选直接子元素（`minOccurs="0" maxOccurs="1"`），包含 0 或多个 `<definedName>` 子元素。
- **ECMA-376 Part 1 §18.2.5（`definedName`，`CT_DefinedName`）**：
  - 文本内容类型为 `ST_Formula`（`ST_Xstring` 派生，不含前导 `=`）。
  - `name`（`ST_Xstring`）：必填。
  - `comment`、`customMenu`、`description`、`help`、`statusBar`、`shortcutKey`（`ST_Xstring`）：可选。
  - `localSheetId`、`functionGroupId`（`xsd:unsignedInt`）：可选；`localSheetId` 为 `<sheets>` 中 0-based 位置索引，省略表示工作簿级全局名称。
  - `hidden`、`function`、`vbProcedure`、`xlm`、`publishToServer`、`workbookParameter`（`xsd:boolean`）：可选，XSD `default="false"`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[定义名称样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/defined-names.xlsx)中分别创建工作簿级引用名称 `SalesTotal`（`=Data!$A$2:$A$3`）、工作簿级隐藏常量 `HiddenConst`（`=42`，`visible=false`）与工作表级局部名称 `LocalRate`（`=0.15`）后，Excel 在 `xl/workbook.xml` 中写出：

```xml
<definedNames>
  <definedName name="HiddenConst" hidden="1">42</definedName>
  <definedName name="LocalRate" localSheetId="0">0.15</definedName>
  <definedName name="SalesTotal">Data!$A$2:$A$3</definedName>
</definedNames>
```

- 写出 `<definedName>` 正文时去掉前导 `=`，直接以元素文本保存公式或引用表达式。
- 工作簿级名称省略 `localSheetId`；工作表级名称写出 0-based `localSheetId`（对应 `<sheets>` 列表中的位置索引，而非 `sheetId`）。
- 隐藏名称写出 `hidden="1"`，可见名称省略 `hidden`。
- 不含定义名称的工作簿（如[单元格值样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx)）直接省略 `<definedNames>` 容器。

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、`comment`、`customMenu`、`description`、`help`、`statusBar`、`shortcutKey`、`function`、`vbProcedure`、`xlm`、`functionGroupId`、`publishToServer`、`workbookParameter` 属性写出，以及内建打印区域 `_xlnm.Print_Area` 均未实测。
