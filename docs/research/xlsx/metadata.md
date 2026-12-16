# `xl/metadata.xml`（Sheet Metadata Part）规范与 Excel 实测记录

本文档记录 `.xlsx` 单元格/值元数据 Part（`xl/metadata.xml`）的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、OLAP `<mdxMetadata>` 与 `<valueMetadata>`（富数据类型如 Stocks/Geography）。

---

## 1. 规范条款（ECMA-376 Part 1 §12.3.10 & §18.9）

- **Part 定位（§12.3.10）**：通过 `workbook.xml.rels` 中的 `sheetMetadata` 关系定位（Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata`；Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/sheetMetadata`），工作簿最多包含 1 个 `sheetMetadata` Part。
- **根元素 `<metadata>`（§18.9.8）**：按严格顺序包含可选子区块：`<metadataTypes>` → `<metadataStrings>` → `<mdxMetadata>` → `<futureMetadata>`（0..unbounded）→ `<cellMetadata>` → `<valueMetadata>` → `<extLst>`。
- **`<metadataTypes>` / `<metadataType>`（§18.9.11 / §18.9.10）**：容器至少含 1 条 `<metadataType>`；必填 `name`（`ST_Xstring`）与 `minSupportedVersion`（`xsd:unsignedInt`），其余 26 个行为标志均为可选 `xsd:boolean`（默认 `false`）。
- **`<metadataStrings>` / `<s>`（§18.9.9 / §18.9.15）**：容器至少含 1 条 `<s v="..."/>`（`v` 为必填 `ST_Xstring` 属性）。
- **`<futureMetadata>` / `<bk>`（§18.9.4 / §18.9.2）**：必填 `name`，可选 `count`，包含 0..unbounded 个 `<bk>`（内嵌可选 `<extLst>`）及容器级可选 `<extLst>`。
- **`<cellMetadata>` / `<valueMetadata>`（§18.9.3 / §18.9.18）**：容器至少含 1 个 `<bk>`，每个 `<bk>` 至少含 1 条 `<rc t="..." v="..."/>`（`t` 为 1-based 类型下标，`v` 为 0-based 元数据索引）。单元格 `<c cm="1"/>`（1-based）指向 `<cellMetadata>` 的第 1 个 `<bk>`。

---

## 2. Excel 实测（Mac Excel `16.115.3`）

在 `excel-native/workbook/dynamic-array-metadata.xlsx` 中通过 Excel 原生写入动态数组公式 `=SEQUENCE(3,1)` 并保存：
- `xl/_rels/workbook.xml.rels` 自动生成 `Type=".../relationships/sheetMetadata" Target="metadata.xml"`；
- `xl/worksheets/sheet1.xml` 写出 `<c r="C1" cm="1"><f t="array" ref="C1:C3">_xlfn.SEQUENCE(3,1)</f><v>1</v></c>` 及溢出值 `C2=2`、`C3=3`；
- `xl/metadata.xml` 实际写出：
  - `<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>`
  - `<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>`
  - `<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>`
