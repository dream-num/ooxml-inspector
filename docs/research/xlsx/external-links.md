# 外部链接（`xl/externalLinks/externalLink*.xml`）

外部工作簿引用由 `xl/workbook.xml` 的 `<externalReferences>` 按 1-based 顺序索引（对应公式中的 `[1]`），再经 `externalLink` 关系指向 `xl/externalLinks/externalLink*.xml`。Excel for Mac 原生保存时会在 `<externalBook>` 开头写出 `mc:Ignorable="x14 xxl21"` 命名空间下的 `<xxl21:alternateUrls>` 扩展，且缓存 `<sheetData sheetId="0">` 使用 0-based 索引对应 `<sheetNames>`。

## 规范

依据 ECMA-376 Part 1 §12.3.8（External Workbook References Part）与 §18.14（`CT_ExternalLink`、`CT_ExternalBook`、`CT_DdeLink`、`CT_OleLink`）：

- **关系定位**：
  - `xl/workbook.xml` 的 `<externalReferences>` 按 1-based 公式索引顺序（公式中的 `[1]` 对应第 1 项）列出 `<externalReference r:id="..."/>`；
  - 每个 `r:id` 在 `xl/_rels/workbook.xml.rels` 中指向关系类型为 `externalLink` 的 `xl/externalLinks/externalLink*.xml`：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink`；
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/externalLink`。
- **`CT_ExternalLink` 结构**：
  - 根元素 `<externalLink>` 下按序包含至多 1 个主体元素（`<externalBook>`、`<ddeLink>` 或 `<oleLink>` 互斥）及可选的 `<extLst>`。
  - `<externalBook r:id="...">` 下按序包含可选 `<sheetNames>`（含 1..n `<sheetName val="..."/>`）、可选 `<definedNames>`（含 0..n `<definedName name="..." refersTo="..." sheetId="..."/>`）与可选 `<sheetDataSet>`（含 1..n `<sheetData sheetId="..." refreshError="...">`，内含 `<row r="...">` / `<cell r="..." t="..." vm="..."><v>...</v></cell>`）。
  - `<externalBook r:id>` 在 `xl/externalLinks/_rels/externalLink*.xml.rels` 中对应关系类型为 `externalLinkPath`、`TargetMode="External"` 的外部文件路径。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在 Excel 中同时打开源工作簿 `extsource.xlsx`（`Sheet1!A1=123.5`、`B1="SourceText"`、`C1=TRUE`，命名区域 `ExternalRate=Sheet1!$A$1`）与消费工作簿 `extlink.xlsx`（引用 `=[extsource.xlsx]Sheet1!A1`、`B1`、`C1` 与 `=extsource.xlsx!ExternalRate`）并保存为[外部链接样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/external-links.xlsx)：

- `xl/workbook.xml` 写入 `<externalReferences><externalReference r:id="rId2"/></externalReferences>`，`xl/_rels/workbook.xml.rels` 将 `rId2` 指向 `externalLinks/externalLink1.xml`（`Type=".../relationships/externalLink"`）。
- `xl/worksheets/sheet1.xml` 中的外部公式被重写为 1-based 外部链接索引：`<f>[1]Sheet1!A1</f>`、`<f>[1]!ExternalRate</f>`。
- `xl/externalLinks/externalLink1.xml` 除标准 `<sheetNames>`、`<definedNames>`、`<sheetDataSet>` 外，还在 `<externalBook>` 开头写出 `mc:Ignorable="x14 xxl21"` 命名空间下的 `<xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>`（入库样张已将 `rId2` 中的本机绝对路径脱敏为 `/fixture/extsource.xlsx`）；该非主命名空间 MCE 扩展位于 `<sheetNames>` 之前。
- `<sheetData sheetId="0">` 使用 0-based 索引对应 `<sheetNames>` 中的第 0 项 `Sheet1`；缓存 `<cell>` 数值省略 `t`、文本写 `t="str"`、布尔写 `t="b"` 与 `<v>1</v>`。

## 未实测范围

以下分支仅核对 ECMA-376 Part 1 §18.14 XSD，未在 Excel for Mac 触发保存验证，且未覆盖 Windows Excel、Excel for the Web 与边界输入重存：

- Strict 命名空间（`http://purl.oclc.org/ooxml/spreadsheetml/main` + `http://purl.oclc.org/ooxml/officeDocument/relationships`）的外部链接保存输出；
- `<ddeLink>`（`ddeItems` / `ddeItem` / `values` / `value` / `val`）与 `<oleLink>`（`oleItems` / `oleItem`）；
- `<sheetData refreshError="1">`、多外部工作簿（`externalLink2.xml`）及 `<cell vm="..."/>` 元数据索引。
