# 外部链接（`xl/externalLinks/externalLink*.xml`）

外部工作簿引用由 `xl/workbook.xml` 的 `<externalReferences>` 按 1-based 顺序索引（对应公式中的 `[1]`），再经 `externalLink` 关系指向 `xl/externalLinks/externalLink*.xml`。Excel for Mac 原生样张在 `<externalBook>` 开头写出 `<xxl21:alternateUrls>`，其中的绝对路径与主路径分别引用两条外部关系。缓存 `<sheetData sheetId="0">` 使用 0-based 索引对应 `<sheetNames>`。

## 规范

依据 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §12.3.8（External Workbook References Part）与 §18.14（`CT_ExternalLink`、`CT_ExternalBook`、`CT_DdeLink`、`CT_OleLink`）：

- **关系定位**：
  - `xl/workbook.xml` 的 `<externalReferences>` 按 1-based 公式索引顺序（公式中的 `[1]` 对应第 1 项）列出 `<externalReference r:id="..."/>`；
  - 每个 `r:id` 在 `xl/_rels/workbook.xml.rels` 中指向关系类型为 `externalLink` 的 `xl/externalLinks/externalLink*.xml`：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink`；
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/externalLink`。
- **`CT_ExternalLink` 结构**：
  - 根元素 `<externalLink>` 下按序包含至多 1 个主体元素（`<externalBook>`、`<ddeLink>` 或 `<oleLink>` 互斥）及可选的 `<extLst>`。
  - `<externalBook r:id="...">` 下按序包含可选 `<sheetNames>`（含 1..n `<sheetName val="..."/>`）、可选 `<definedNames>`（含 0..n `<definedName name="..." refersTo="..." sheetId="..."/>`）与可选 `<sheetDataSet>`（含 1..n `<sheetData sheetId="..." refreshError="...">`，内含 `<row r="...">` / `<cell r="..." t="..." vm="..."><v>...</v></cell>`）。
  - `<externalBook r:id>` 在 `xl/externalLinks/_rels/externalLink*.xml.rels` 中对应关系类型为 `externalLinkPath`、`TargetMode="External"` 的外部文件路径。

### 替代 URL 与服务标识

[MS-XLSX §2.4.97](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/452524b4-b22f-45a9-aac1-81fdd1f1db6c) 在 `http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021` 命名空间中声明全局元素 `alternateUrls`。下文用 `xxl21` 表示该命名空间。

- [§2.6.228](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cd7a81dc-3673-4acb-aefb-c7f02ffd9a88) 的 `CT_ExternalBookAlternateUrls` 按序允许 `<xxl21:absoluteUrl>` 和 `<xxl21:relativeUrl>` 各出现 0–1 次。服务提供的 `driveId`、`itemId` 是独立可选的无前缀 `xsd:string` 属性。四项均无默认值，XSD 允许空容器。
- 两个子元素均使用 [§2.6.227](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/09feae0c-01cb-49da-8cd6-0b2511af331f) 的 `CT_AlternateUrl`，无子元素，必填的 `r:id` 引用外部工作簿文件路径关系。[§5.34 完整 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ffd38ada-cfa5-4242-976b-198f6fd508d9) 导入 Transitional 关系命名空间 `http://schemas.openxmlformats.org/officeDocument/2006/relationships`，未另列 Strict 变体。
- 上述扩展条款明确了容器内部顺序，未规定容器与 `<externalBook>` 标准子元素的相对顺序。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在 Excel 中同时打开源工作簿 `extsource.xlsx`（`Sheet1!A1=123.5`、`B1="SourceText"`、`C1=TRUE`，命名区域 `ExternalRate=Sheet1!$A$1`）与消费工作簿 `extlink.xlsx`（引用 `=[extsource.xlsx]Sheet1!A1`、`B1`、`C1` 与 `=extsource.xlsx!ExternalRate`）并保存为[外部链接样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/external-links.xlsx)：

- `xl/workbook.xml` 写入 `<externalReferences><externalReference r:id="rId2"/></externalReferences>`，`xl/_rels/workbook.xml.rels` 将 `rId2` 指向 `externalLinks/externalLink1.xml`（`Type=".../relationships/externalLink"`）。
- `xl/worksheets/sheet1.xml` 中的外部公式被重写为 1-based 外部链接索引：`<f>[1]Sheet1!A1</f>`、`<f>[1]!ExternalRate</f>`。
- `xl/externalLinks/externalLink1.xml` 根元素声明 `mc:Ignorable="x14 xxl21"`。`<externalBook r:id="rId1">` 在 `<sheetNames>` 之前写出 `<xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>`，省略相对 URL 和两个服务标识。
- `xl/externalLinks/_rels/externalLink1.xml.rels` 中，两条关系均为 `externalLinkPath`，均声明 `TargetMode="External"`。`rId1` 指向 `extsource.xlsx`，`rId2` 的绝对路径已脱敏为 `/fixture/extsource.xlsx`。
- `<sheetData sheetId="0">` 使用 0-based 索引对应 `<sheetNames>` 中的第 0 项 `Sheet1`；缓存 `<cell>` 数值省略 `t`、文本写 `t="str"`、布尔写 `t="b"` 与 `<v>1</v>`。

## 未实测范围

桌面 Excel 打开含外部链接的工作簿时会提示更新链接，边界输入的读取与重存行为未实测。Windows Excel 和 Excel for the Web 未实测。以下分支仅核对规范，未实测原生写出。

- `<xxl21:relativeUrl>`、`driveId`、`itemId` 及空的 `<xxl21:alternateUrls/>`。
- Strict 工作簿中的外部链接，包括 `<xxl21:alternateUrls>` 及其关系属性的命名空间。
- `<ddeLink>`（`ddeItems` / `ddeItem` / `values` / `value` / `val`）与 `<oleLink>`（`oleItems` / `oleItem`）；
- `<sheetData refreshError="1">`、多外部工作簿（`externalLink2.xml`）及 `<cell vm="..."/>` 元数据索引。
