# 定义名称（`<definedNames>`）

工作簿级与工作表级定义名称统一保存在 `xl/workbook.xml` 的 `<definedNames>` 中，正文为不含前导 `=` 的公式或引用表达式。工作表级局部名称的 `localSheetId` 指向 `<sheets>` 列表中的 0-based 位置索引，而非 `sheetId`；无定义名称的工作簿直接省略 `<definedNames>`。

## 规范

[ECMA-376 Part 1 §18.2.5–6](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 与下列 XSD 类型未列出 Unicode 折叠表。[Microsoft 的公式名称说明](https://support.microsoft.com/en-us/excel/names-in-formulas)规定同一作用域内名称唯一，忽略大小写，局部同名项默认优先。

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

## Excel for Mac 16.115.3（16.115.26112915，zh_CN）实测

### Unicode 名称匹配

macOS 27.2.1（26B131，arm64），系统区域 zh_CN，首选语言 zh-Hans-CN。以下均为 Transitional 工作簿，用 AppleScript 串行操作 Excel，在保存前读取 Data 的单元格值，保存后核对 `xl/workbook.xml` 与工作表公式和缓存。

**原生写出**。按[页签重命名实验](./workbook.md#unicode-名称匹配)的顺序用 `make new named item` 创建工作簿级常量，从 2 到 17 依次赋值。重存仅有 `Kısa=2`、`Kisa=3`、`i=6`、`İ=5`、`ẞ=10`、`ς=13`、`ä=15`、`ж=17` 八项。同组后写项替换前项，`İ`（U+0130）与 `I`（U+0049，后被 `i` 替换）可以共存。

**边界输入读取与重存**。在上述页签实验的 openpyxl 3.1.3 输入中依次定义全局 `Kısa`（U+0131）为 11、全局 `Kisa`（U+0069）为 12。第二份仅把后者改为 Data 局部名称。Data!A1:A4 依次写入 `=Kısa`、`=Kisa`、`=KISA`、`=KıSA`。两份均无修复弹窗打开，读数及缓存均为 11、12、12、11。重存的 `<f>` 依次为 `Kısa`、`Kisa`、`Kisa`、`Kısa`。两份均先写出 Kisa 再写出 Kısa，只有[第二份的 Kisa](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/unicode-name-lookup.xlsx) 带 `localSheetId="0"`。

对照组按[页签表格](./workbook.md#unicode-名称匹配)顺序创建同名全局常量 11 至 17，在 Data 的 A 列用 `=名称` 查询同一批拼写。命中分组与页签一致，公式改写为声明拼写，缓存分别为 11 至 17。只有 I 而无 İ、ı 时，后两项读数为空，重存缓存均为 `#NAME?`。

## 未实测范围

上述名称匹配在其他区域和语言（含土耳其语）、Windows、网页版与 Strict 文件中未实测。样本不足以确定完整 Unicode 比较算法或区域差异。

Windows Excel、Excel for the Web、Strict 写出、`comment`、`customMenu`、`description`、`help`、`statusBar`、`shortcutKey`、`function`、`vbProcedure`、`xlm`、`functionGroupId`、`publishToServer`、`workbookParameter` 属性写出，以及内建打印区域 `_xlnm.Print_Area` 均未实测。
