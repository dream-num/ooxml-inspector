# SpreadsheetML `<styleSheet>` 总览规范与 Excel 实测记录

本文档记录 `xl/styles.xml`（`<styleSheet>`）整体定位、顶层结构与通用解析边界相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。各子区块的细项实测记录在同目录对应专题文档中逐步补充。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **当前实测来源**：既有真 Excel 黄金样张（`excel-native/worksheet/cell-values.xlsx`、`excel-native/workbook/sheets-and-chart-tabs.xlsx` 等）与最小无 `styles.xml` 合成探测工作簿
- **未实测范围**：Windows Excel、Excel for the Web、Strict OOXML 原生保存（含 `<border>` 的 `<start>`/`<end>`）、`<colors>`、`<gradientFill>`、自定义 `<tableStyle>` 等（将在各子专题中逐一实测补充或保留标注）。

---

## 1. Part 定位与可选性

### 规范条款
- **ECMA-376 Part 1 §12.3.20（Styles Part）**：
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/styles`
  - 源端为 `workbook` Part（经 `xl/_rels/workbook.xml.rels` 引用）；一个工作簿最多包含 0 或 1 个 Styles Part（规范允许省略）。
- **ECMA-376 Part 1 §18.8.39（`styleSheet`，`CT_Stylesheet`）**：
  - 根元素为 `<styleSheet>`，命名空间为 SpreadsheetML 主命名空间（Transitional `http://schemas.openxmlformats.org/spreadsheetml/2006/main` 或 Strict `http://purl.oclc.org/ooxml/spreadsheetml/main`）。
  - 全部 11 个顶层子元素均在 XSD 中声明为 `minOccurs="0" maxOccurs="1"`，标准顺序为：`numFmts`、`fonts`、`fills`、`borders`、`cellStyleXfs`、`cellXfs`、`cellStyles`、`dxfs`、`tableStyles`、`colors`、`extLst`。

### Excel 实测（Mac Excel `16.115.3`）
- 观察 `excel-native/worksheet/cell-values.xlsx` 与 `excel-native/workbook/sheets-and-chart-tabs.xlsx`：
  - `xl/_rels/workbook.xml.rels` 通过 Transitional `.../relationships/styles` 指向 `styles.xml`。
  - 当工作簿未使用自定义数字格式与自定义调色板时，Excel 直接省略 `<numFmts>` 与 `<colors>`；空差量表和空表样式容器则写出自闭合 `<dxfs count="0"/>` 与 `<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>`。
  - 根节点末尾可附带 `<extLst>`（例如 `x14:slicerStyles` 与 `x15:timelineStyles`），且根节点带有 `mc:Ignorable="x14ac x16r2 xr"` 等扩展命名空间属性。
- 最小无 `styles.xml` 工作簿实测：构造仅含 `[Content_Types].xml`、`_rels/.rels`、`xl/workbook.xml`、`xl/_rels/workbook.xml.rels` 与 `xl/worksheets/sheet1.xml`（`A1 = 42`）、完全不含 `styles` 关系与 `xl/styles.xml` 的 `.xlsx`，在 Mac Excel `16.115.3` 中无修复弹窗正常打开且对象模型读出 `A1 = 42.0`，确认 Styles Part 为可选 Part。

---

## 2. 跨子区块的通用规则依据

### 2.1 可选属性、布尔子元素与默认值语义
#### 规范条款
- **ECMA-376 Part 1 §18.8.2（`b`，`CT_BooleanProperty`）**：`val` 属性为可选 `xsd:boolean`，XSD `default="true"`。因此 `<b/>`（元素存在但省略 `val`）等价于 `val="true"`；`<b val="0"/>` 表示显式 `false`；元素本身省略表示未声明。同样适用于 `i`、`strike`、`outline`、`shadow`、`condense`、`extend`。
- **ECMA-376 Part 1 §18.8.43（`u`，`CT_UnderlineProperty`）**：`val` 属性为可选 `ST_UnderlineValues`，XSD `default="single"`。因此 `<u/>` 表示单下划线 `'single'`。
- **ECMA-376 Part 1 §18.8.45（`xf`，`CT_Xf`）**：6 个 `apply*` 属性（`applyNumberFormat`、`applyFont`、`applyFill`、`applyBorder`、`applyAlignment`、`applyProtection`）均在 XSD 中声明为可选 `xsd:boolean`（无固定默认值）。
- **ECMA-376 Part 1 §18.8.14（`dxf`，`CT_Dxf`）**：`<dxf>` 复用 `CT_Font`、`CT_NumFmt`、`CT_Fill`、`CT_CellAlignment`、`CT_Border`、`CT_CellProtection`，语义为差量覆盖，未出现的子元素/属性表示不修改原单元格对应项。

#### Excel 实测（Mac Excel `16.115.3`）
- `excel-native/worksheet/cell-values.xlsx` 的 `<fonts>` 中：
  - 加粗与斜体均写作无属性自闭合标签 `<b/>`、`<i/>`；
  - 字体颜色可省略（如 `fonts[19]` 无 `<color>` 子元素），或写作 `<color theme="1"/>`、`<color rgb="FF006100"/>`。
- `excel-native/worksheet/cell-values.xlsx` 的 `<cellStyleXfs>` 中，多条 `<xf>` 同时省略部分 `apply*` 并显式写出 `applyNumberFormat="0" applyBorder="0" applyAlignment="0" applyProtection="0"`。
- `excel-native/worksheet/cell-values.xlsx` 的 `<fills>` 中，前两项固定为 `<patternFill patternType="none"/>` 与 `<patternFill patternType="gray125"/>`；主题色填充同时写出 `theme` 与 `tint`（如 `<fgColor theme="4" tint="0.79998168889431442"/><bgColor indexed="65"/>`）。

### 2.2 必填子元素与 Strict 变体
#### 规范条款
- **ECMA-376 Part 1 §18.8.38（`stop`，`CT_GradientStop`）**：`position` 为必填属性（`xsd:double`），且包含必填子元素 `<color>`（`minOccurs="1" maxOccurs="1"`）。
- **ECMA-376 Part 1 §18.8.4（`border`，`CT_Border`）**：Transitional 使用 `<left>`/`<right>` 子元素，Strict（ECMA-376 4th Edition Part 1）将其重命名为 `<start>`/`<end>`；两者的子元素类型均为 `CT_BorderPr`。

#### 未实测说明
- Strict OOXML 边框 `<start>`/`<end>` 与 `<gradientFill>` 的 Excel 读写行为当前标注为**未实测**，将在对应子专题中补测或保留标注。
