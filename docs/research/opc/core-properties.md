# OPC Core Properties（`docProps/core.xml`）规范与 Excel 实测记录

本文档记录 ECMA-376 Part 2 §11 核心属性 Part（`docProps/core.xml`）的规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、含混合 `<cp:value xml:lang="...">` 多语种 `<cp:keywords>` 以及 `contentStatus`、`identifier`、`language`、`lastPrinted`、`revision`、`version` 的 Excel 原生写出。

---

## 1. 规范条款（ECMA-376 Part 2 §11）

- **关系定位（§11.1）**：由包级根关系 `/_rels/.rels` 中 `Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"` 指向，单个 OPC 包最多包含 1 个核心属性 Part，且关系目标不能为 `External`。
- **根元素与命名空间**：`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">`，内容模型为 `<xs:all>`，包含 15 个各自至多出现 1 次的可选元素：
  - `cp:` 命名空间：`category`、`contentStatus`、`keywords`（`CT_Keywords` 混合内容，可含 `<cp:value xml:lang="...">`）、`lastModifiedBy`、`lastPrinted`（`xs:dateTime`）、`revision`、`version`；
  - `dc:`（`http://purl.org/dc/elements/1.1/`）：`creator`、`description`、`identifier`、`language`、`subject`、`title`；
  - `dcterms:`（`http://purl.org/dc/terms/`）：`created`、`modified`（W3CDTF 格式，携带 `xsi:type="dcterms:W3CDTF"`）。

---

## 2. Excel 实测（Mac Excel `16.115.3`）

在 `excel-native/workbook/document-properties.xlsx` 中通过 Excel 原生设置内置文档属性并保存：
- `/_rels/.rels` 写出 `Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"`；
- `docProps/core.xml` 按 `<xs:all>` 写出 `<dc:title>Quarterly Report</dc:title>`、`<dc:subject>Finance</dc:subject>`、`<dc:creator>`、`<cp:keywords>xlsx, inspector</cp:keywords>`、`<dc:description>Sample description</dc:description>`、`<cp:lastModifiedBy>`、`<dcterms:modified xsi:type="dcterms:W3CDTF">...</dcterms:modified>` 与 `<cp:category>Reports</cp:category>`。
