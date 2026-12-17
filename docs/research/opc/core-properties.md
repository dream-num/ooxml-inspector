# OPC Core Properties（`docProps/core.xml`）

`docProps/core.xml` 是 OPC 包级核心属性 Part，由 `/_rels/.rels` 中 `core-properties` 关系定位，单包最多包含 1 个且不允许外部目标。根元素 `<cp:coreProperties>` 采用 `<xs:all>` 组合 `cp:`、`dc:`、`dcterms:` 下的 15 个可选元素，Excel for Mac 原生保存时仅写出已设置字段及 W3CDTF 时间戳。

## 规范

- **关系定位（ECMA-376 Part 2 §11.1）**：由包级根关系 `/_rels/.rels` 中 `Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"` 指向；单个 OPC 包最多包含 1 个核心属性 Part，且关系目标不能为 `External`。
- **根元素与命名空间（ECMA-376 Part 2 §11）**：根元素为 `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties">`，内容模型为 `<xs:all>`，包含 15 个各自至多出现 1 次的可选元素：
  - `cp:` 命名空间（`http://schemas.openxmlformats.org/package/2006/metadata/core-properties`）：`category`、`contentStatus`、`keywords`（`CT_Keywords` 混合内容，可含 `<cp:value xml:lang="...">`）、`lastModifiedBy`、`lastPrinted`（`xs:dateTime`）、`revision`、`version`；
  - `dc:` 命名空间（`http://purl.org/dc/elements/1.1/`）：`creator`、`description`、`identifier`、`language`、`subject`、`title`；
  - `dcterms:` 命名空间（`http://purl.org/dc/terms/`）：`created`、`modified`（W3CDTF 格式，携带 `xsi:type="dcterms:W3CDTF"`）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[文档属性样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/document-properties.xlsx)中通过 Excel 设置内置文档属性并保存：

- `/_rels/.rels` 写出 `Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"`；
- `docProps/core.xml` 按 `<xs:all>` 写出 `<dc:title>Quarterly Report</dc:title>`、`<dc:subject>Finance</dc:subject>`、`<dc:creator>`、`<cp:keywords>xlsx, inspector</cp:keywords>`、`<dc:description>Sample description</dc:description>`、`<cp:lastModifiedBy>`、`<dcterms:modified xsi:type="dcterms:W3CDTF">...</dcterms:modified>` 与 `<cp:category>Reports</cp:category>`。

## 未实测范围

Windows Excel、Excel for the Web、含混合 `<cp:value xml:lang="...">` 多语种 `<cp:keywords>`、`contentStatus`/`identifier`/`language`/`lastPrinted`/`revision`/`version` 的 Excel 原生写出，以及边界输入读取与重存行为均未实测。
