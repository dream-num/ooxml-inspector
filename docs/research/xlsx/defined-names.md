# SpreadsheetML `<definedNames>` / `<definedName>` 规范与 Excel 实测记录

本文档记录 `xl/workbook.xml` 中命名区域/常量容器 `<definedNames>` 与 `<definedName>`（`CT_DefinedName`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **实测样张**：`excel-native/workbook/defined-names.xlsx`（脱敏入库）
- **未实测范围**：Windows Excel、Excel for the Web、`comment`/`customMenu`/`description`/`help`/`statusBar`/`shortcutKey`/`function`/`vbProcedure`/`xlm`/`functionGroupId`/`publishToServer`/`workbookParameter` 属性写出、以及内建打印区域 `_xlnm.Print_Area`。

---

## 1. 元素结构与 XSD 约束

### 规范条款
- **ECMA-376 Part 1 §18.2.6（`definedNames`，`CT_DefinedNames`）**：
  - `<workbook>` 的可选直接子元素（`minOccurs="0" maxOccurs="1"`），包含 0 或多个 `<definedName>` 子元素。
- **ECMA-376 Part 1 §18.2.5（`definedName`，`CT_DefinedName`）**：
  - 文本内容类型为 `ST_Formula`（`ST_Xstring` 派生，不含前导 `=`）。
  - 属性定义：
    - `name`（`ST_Xstring`，**必填**）
    - `comment`、`customMenu`、`description`、`help`、`statusBar`、`shortcutKey`（可选 `ST_Xstring`）
    - `localSheetId`、`functionGroupId`（可选 `xsd:unsignedInt`；`localSheetId` 为 `<sheets>` 中 0-based 位置索引，省略表示工作簿级全局名称）
    - `hidden`、`function`、`vbProcedure`、`xlm`、`publishToServer`、`workbookParameter`（可选 `xsd:boolean`，XSD `default="false"`）

---

## 2. Excel 原生写出行为

### Excel 实测（Mac Excel `16.115.3`）
在 `excel-native/workbook/defined-names.xlsx` 中分别创建工作簿级引用名称 `SalesTotal`（`=Data!$A$2:$A$3`）、工作簿级隐藏常量 `HiddenConst`（`=42`，`visible=false`）与工作表级局部名称 `LocalRate`（`=0.15`）后，Excel 在 `xl/workbook.xml` 中写出：

```xml
<definedNames>
  <definedName name="HiddenConst" hidden="1">42</definedName>
  <definedName name="LocalRate" localSheetId="0">0.15</definedName>
  <definedName name="SalesTotal">Data!$A$2:$A$3</definedName>
</definedNames>
```

观察到的关键事实：
1. Excel 写出 `<definedName>` 正文时去掉了前导 `=`，纯公式/引用表达式直接作为元素文本内容。
2. 工作簿级名称省略 `localSheetId`；工作表级名称写出 0-based `localSheetId`（对应 `<sheets>` 列表中的位置索引，而非 `sheetId`）。
3. 隐藏名称写出 `hidden="1"`，可见名称省略 `hidden`。
4. 不含任何定义名称的工作簿（如 `excel-native/worksheet/cell-values.xlsx`）直接省略 `<definedNames>` 容器。
