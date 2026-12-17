# 单元格与值元数据（`xl/metadata.xml`）

工作簿最多包含 1 个 `sheetMetadata` Part（`xl/metadata.xml`），通过 `workbook.xml.rels` 定位，用于承载动态数组等扩展元数据。单元格的 1-based 属性 `cm` 指向 `<cellMetadata>` 中的 `<bk>`，`<rc t="..." v="..."/>` 再分别按 1-based 类型下标与 0-based 元数据索引关联到 `<metadataTypes>` 与 `<futureMetadata>`。

## 规范

- **ECMA-376 Part 1 §12.3.10（Sheet Metadata Part）**：
  - 通过 `workbook.xml.rels` 的 `sheetMetadata` 关系定位，工作簿最多包含 1 个 `sheetMetadata` Part。
  - 关系类型 URI：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/sheetMetadata`
- **ECMA-376 Part 1 §18.9.8（`metadata`）**：根元素 `<metadata>` 按严格顺序包含可选子区块：`<metadataTypes>` → `<metadataStrings>` → `<mdxMetadata>` → `<futureMetadata>`（`0..unbounded`）→ `<cellMetadata>` → `<valueMetadata>` → `<extLst>`。
- **ECMA-376 Part 1 §18.9.11、§18.9.10（`<metadataTypes>` / `<metadataType>`）**：容器至少含 1 条 `<metadataType>`；必填 `name`（`ST_Xstring`）与 `minSupportedVersion`（`xsd:unsignedInt`），其余 26 个行为标志均为可选 `xsd:boolean`（默认 `false`）。
- **ECMA-376 Part 1 §18.9.9、§18.9.15（`<metadataStrings>` / `<s>`）**：容器至少含 1 条 `<s v="..."/>`（`v` 为必填 `ST_Xstring` 属性）。
- **ECMA-376 Part 1 §18.9.4、§18.9.2（`<futureMetadata>` / `<bk>`）**：必填 `name`，可选 `count`，包含 `0..unbounded` 个 `<bk>`（内嵌可选 `<extLst>`）及容器级可选 `<extLst>`。
- **ECMA-376 Part 1 §18.9.3、§18.9.18（`<cellMetadata>` / `<valueMetadata>`）**：容器至少含 1 个 `<bk>`，每个 `<bk>` 至少含 1 条 `<rc t="..." v="..."/>`（`t` 为 1-based 类型下标，`v` 为 0-based 元数据索引）。单元格 `<c cm="1"/>`（1-based）指向 `<cellMetadata>` 的第 1 个 `<bk>`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[动态数组元数据样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/dynamic-array-metadata.xlsx)中写入动态数组公式 `=SEQUENCE(3,1)` 并保存：

- `xl/_rels/workbook.xml.rels` 自动生成 `Type=".../relationships/sheetMetadata" Target="metadata.xml"`。
- `xl/worksheets/sheet1.xml` 写出 `<c r="C1" cm="1"><f t="array" ref="C1:C3">_xlfn.SEQUENCE(3,1)</f><v>1</v></c>` 及溢出值 `C2=2`、`C3=3`。
- `xl/metadata.xml` 实际写出以下三个子区块：

```xml
<metadataTypes count="1">
  <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>
</metadataTypes>
<futureMetadata name="XLDAPR" count="1">
  <bk>
    <extLst>
      <ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">
        <xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>
      </ext>
    </extLst>
  </bk>
</futureMetadata>
<cellMetadata count="1">
  <bk><rc t="1" v="0"/></bk>
</cellMetadata>
```

## 未实测范围

Windows Excel、Excel for the Web、Strict 写出、OLAP `<mdxMetadata>` 与 `<valueMetadata>`（富数据类型如 Stocks、Geography）均未实测。
