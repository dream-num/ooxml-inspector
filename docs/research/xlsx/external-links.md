# 外部链接 Part（`xl/externalLinks/externalLink*.xml`）

- 对应规范：ECMA-376 Part 1 §12.3.8（External Workbook References Part）、§18.14（`CT_ExternalLink`、`CT_ExternalBook`、`CT_DdeLink`、`CT_OleLink`）
- 实测环境：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- 黄金样张：`packages/xlsx/tests/fixtures/excel-native/workbook/external-links.xlsx`

## 1. 规范定义摘要

1. **关系定位**：
   - `xl/workbook.xml` 的 `<externalReferences>` 按 1-based 公式索引顺序（公式中的 `[1]` 对应第 1 项）列出 `<externalReference r:id="..."/>`；
   - 每个 `r:id` 在 `xl/_rels/workbook.xml.rels` 中指向关系类型为 `externalLink`（Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink`；Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/externalLink`）的 `xl/externalLinks/externalLink*.xml`。
2. **`CT_ExternalLink` 结构**：
   - 根元素 `<externalLink>` 下按序包含至多 1 个主体元素（`<externalBook>`、`<ddeLink>` 或 `<oleLink>` 互斥）及可选的 `<extLst>`。
   - `<externalBook r:id="...">` 下按序包含可选 `<sheetNames>`（含 1..n `<sheetName val="..."/>`）、可选 `<definedNames>`（含 0..n `<definedName name="..." refersTo="..." sheetId="..."/>`）与可选 `<sheetDataSet>`（含 1..n `<sheetData sheetId="..." refreshError="...">`，内含 `<row r="...">` / `<cell r="..." t="..." vm="..."><v>...</v></cell>`）。
   - `<externalBook r:id>` 在 `xl/externalLinks/_rels/externalLink*.xml.rels` 中对应关系类型为 `externalLinkPath`、`TargetMode="External"` 的外部文件路径。

## 2. 真机 Excel 实测观察（`excel-native/workbook/external-links.xlsx`）

在 Mac Excel `16.115.3` 中同时打开源工作簿 `extsource.xlsx`（`Sheet1!A1=123.5`、`B1="SourceText"`、`C1=TRUE`，命名区域 `ExternalRate=Sheet1!$A$1`）与消费工作簿 `extlink.xlsx`（引用 `=[extsource.xlsx]Sheet1!A1`、`B1`、`C1` 与 `=extsource.xlsx!ExternalRate`）并保存：
1. `xl/workbook.xml` 写入 `<externalReferences><externalReference r:id="rId2"/></externalReferences>`，`xl/_rels/workbook.xml.rels` 将 `rId2` 指向 `externalLinks/externalLink1.xml`（`Type=".../relationships/externalLink"`）。
2. `xl/worksheets/sheet1.xml` 中的外部公式被重写为 1-based 外部链接索引：`<f>[1]Sheet1!A1</f>`、`<f>[1]!ExternalRate</f>`。
3. `xl/externalLinks/externalLink1.xml` 除标准 `<sheetNames>`、`<definedNames>`、`<sheetDataSet>` 外，还在 `<externalBook>` 开头写出 `mc:Ignorable="x14 xxl21"` 命名空间下的 `<xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>`（入库样张已将 `rId2` 中的本机绝对路径脱敏为 `/fixture/extsource.xlsx`）。解析器必须忽略 `<externalBook>` 内的非主命名空间 MCE 扩展元素，同时允许通过 `xmlDocument()` 无损读取。
4. `<sheetData sheetId="0">` 使用 0-based 索引对应 `<sheetNames>` 中的第 0 项 `Sheet1`；缓存 `<cell>` 数值省略 `t`、文本写 `t="str"`、布尔写 `t="b"` 与 `<v>1</v>`。

## 3. 未实测项

以下分支已按 ECMA-376 Part 1 §18.14 XSD 实现并通过合成单元测试覆盖，但未在真机 Mac Excel 中触发保存验证：
- Strict 命名空间（`http://purl.oclc.org/ooxml/spreadsheetml/main` + `http://purl.oclc.org/ooxml/officeDocument/relationships`）的外部链接保存输出；
- `<ddeLink>`（`ddeItems` / `ddeItem` / `values` / `value` / `val`）与 `<oleLink>`（`oleItems` / `oleItem`）；
- `<sheetData refreshError="1">`、多外部工作簿（`externalLink2.xml`）及 `<cell vm="..."/>` 元数据索引。
