# 样式表总览（`xl/styles.xml`）

样式表（`xl/styles.xml`，`<styleSheet>`）为工作簿级可选 Part，11 个顶层子元素全部可选且按固定顺序排列。Excel 可无弹窗打开完全不含 `styles.xml` 的工作簿，原生写出时省略未使用的 `<numFmts>` 与 `<colors>`，并为布尔样式子元素（如 `<b/>`、`<i/>`）省略默认的 `val="true"`。

## 规范

- **Part 定位与可选性（ECMA-376 Part 1 §12.3.20）**：
  - 源端为 `workbook` Part（经 `xl/_rels/workbook.xml.rels` 引用），工作簿最多包含 0 或 1 个 Styles Part（允许省略）。
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/styles`
- **根元素与顶层子元素顺序（ECMA-376 Part 1 §18.8.39，`styleSheet`，`CT_Stylesheet`）**：
  - 根元素为 `<styleSheet>`，使用 SpreadsheetML 主命名空间（Transitional `http://schemas.openxmlformats.org/spreadsheetml/2006/main` 或 Strict `http://purl.oclc.org/ooxml/spreadsheetml/main`）。
  - 全部 11 个顶层子元素在 XSD 中均为 `minOccurs="0" maxOccurs="1"`，标准顺序依次为：[numFmts](./num-fmts.md)、[fonts](./fonts.md)、[fills](./fills.md)、[borders](./borders.md)、[cellStyleXfs](./xfs.md)、[cellXfs](./xfs.md)、[cellStyles](./xfs.md)、[dxfs](./dxfs-table-styles.md)、[tableStyles](./dxfs-table-styles.md)、[colors](./colors.md)、`extLst`。
  - 跨子区块的坐标级继承、索引解析、命名样式与主题颜色语义另见[行、列与单元格样式索引](./direct.md)、[单元格坐标样式规则](./coordinate-spec.md)、[命名样式与 apply 标记](./xf-application.md)及[默认主题、字体与颜色](./theme-resolution.md)。
- **布尔子元素与默认值（ECMA-376 Part 1 §18.8.2、§18.8.43）**：
  - `b`（`CT_BooleanProperty`）的 `val` 属性为可选 `xsd:boolean`，XSD `default="true"`。`<b/>`（元素存在但省略 `val`）等价于 `val="true"`；`<b val="0"/>` 表示显式 `false`；元素省略表示未声明。相同规则适用于 `i`、`strike`、`outline`、`shadow`、`condense`、`extend`。
  - `u`（`CT_UnderlineProperty`）的 `val` 属性为可选 `ST_UnderlineValues`，XSD `default="single"`；`<u/>` 表示单下划线 `single`。
- **`apply*` 属性与差量语义（ECMA-376 Part 1 §18.8.45、§18.8.14）**：
  - `xf`（`CT_Xf`）的 6 个 `apply*` 属性（`applyNumberFormat`、`applyFont`、`applyFill`、`applyBorder`、`applyAlignment`、`applyProtection`）均声明为可选 `xsd:boolean`，无固定默认值。
  - `dxf`（`CT_Dxf`）复用 `CT_Font`、`CT_NumFmt`、`CT_Fill`、`CT_CellAlignment`、`CT_Border`、`CT_CellProtection`，语义为差量覆盖；未出现的子元素或属性不修改原单元格对应项。
- **必填子元素与 Strict 变体（ECMA-376 Part 1 §18.8.38、§18.8.4）**：
  - `stop`（`CT_GradientStop`）的 `position` 为必填 `xsd:double`，包含必填子元素 `<color>`（`minOccurs="1" maxOccurs="1"`）。
  - `border`（`CT_Border`）在 Transitional 中使用 `<left>`、`<right>`，在 Strict（ECMA-376 4th Edition Part 1）中重命名为 `<start>`、`<end>`；两者的子元素类型均为 `CT_BorderPr`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

观察[单元格值样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cell-values.xlsx)与[工作表与图表标签页样张](../../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)：

- `xl/_rels/workbook.xml.rels` 通过 Transitional `.../relationships/styles` 指向 `styles.xml`。
- 未使用自定义数字格式与自定义调色板时，Excel 直接省略 `<numFmts>` 与 `<colors>`；空差量表和空表样式容器写出自闭合 `<dxfs count="0"/>` 与 `<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>`。
- 根节点末尾可附带 `<extLst>`（例如 `x14:slicerStyles` 与 `x15:timelineStyles`），根节点携带 `mc:Ignorable="x14ac x16r2 xr"` 等扩展命名空间属性。
- 在 `cell-values.xlsx` 的各子区块中：
  - `<fonts>` 中加粗与斜体写作无属性自闭合标签 `<b/>`、`<i/>`；字体颜色可省略（如 `fonts[19]` 无 `<color>` 子元素），或写作 `<color theme="1"/>`、`<color rgb="FF006100"/>`。
  - `<cellStyleXfs>` 中多条 `<xf>` 同时省略部分 `apply*` 并显式写出 `applyNumberFormat="0" applyBorder="0" applyAlignment="0" applyProtection="0"`。
  - `<fills>` 前两项固定为 `<patternFill patternType="none"/>` 与 `<patternFill patternType="gray125"/>`；主题色填充同时写出 `theme` 与 `tint`（如 `<fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="65"/>`）。

### 无 `styles.xml` 边界输入读取

直接构造仅含 `[Content_Types].xml`、`_rels/.rels`、`xl/workbook.xml`、`xl/_rels/workbook.xml.rels` 与 `xl/worksheets/sheet1.xml`（`A1 = 42`）、完全不含 `styles` 关系与 `xl/styles.xml` 的最小合成输入，Excel 无修复弹窗打开，对象模型读出 `A1 = 42.0`，确认 Styles Part 为可选 Part。

## 未实测范围

Windows Excel、Excel for the Web、Strict OOXML 原生保存（含 `<border>` 的 `<start>`/`<end>`）、`<gradientFill>`、自定义 `<tableStyle>` 与 `<colors>` 在本总览中未实测（各子区块的专项实测见上文链接的同目录子专题档案）。
