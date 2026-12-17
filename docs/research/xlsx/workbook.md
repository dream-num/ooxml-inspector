# 工作簿入口（`xl/workbook.xml`）

工作簿入口 Part 通过根关系 `/_rels/.rels` 的 `officeDocument` 关系定位，规范不要求路径固定为 `xl/workbook.xml`。`<sheets>` 同时容纳普通工作表与图表工作表，标签页顺序由文档顺序决定，类型须按 `.rels` 关系 `Type` 区分；`<workbookPr>` 的 `date1904` 读取兼容 `true`/`false`/`1`/`0` 及省略，写出时仅在为 `true` 时输出 `date1904="1"`。

## 规范

- **Part 定位与命名空间（ECMA-376 Part 1 §12.3.23、§18.2.27）**：
  - 工作簿主 Part 通过包级根关系 `/_rels/.rels` 中的 `officeDocument` 关系定位，未强制路径为 `/xl/workbook.xml`；根元素为 `<workbook>`。
  - SpreadsheetML 主命名空间：
    - Transitional：`http://schemas.openxmlformats.org/spreadsheetml/2006/main`
    - Strict：`http://purl.oclc.org/ooxml/spreadsheetml/main`
  - 关系属性命名空间（用于 `<sheet r:id="..."/>`）：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships`
  - 关系类型 URI（`officeDocument`、`worksheet`、`chartsheet`、`sharedStrings` 等）：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/<type>`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/<type>`
- **`<sheets>` 与 `<sheet>`（ECMA-376 Part 1 §18.2.20、§18.2.19、§18.18.68、§12.3.2、§12.3.24）**：
  - `<sheets>` 按标签页显示顺序包含一组 `<sheet>`，必填属性为 `name`、`sheetId` 与 `r:id`，可选属性为 `state`。
  - `state`（`ST_SheetState`）取值为 `visible`、`hidden`、`veryHidden`，省略时默认为 `visible`。
  - 图表工作表（`chartsheet`）与普通工作表（`worksheet`）共享 `<sheets>` 列表，通过 `workbook.xml.rels` 中对应 `r:id` 的关系 `Type` 与目标 Part 的 `ContentType` 区分。
- **`<workbookPr>`（ECMA-376 Part 1 §18.2.28，`CT_WorkbookPr`）**：
  - `date1904` 为 `xsd:boolean`（合法字面量包括 `1`、`0`、`true`、`false`），省略时默认 `false`（1900 日期系统）；为 `true` 时使用 1904 日期系统。
  - 其余属性包括 `codeName`、`defaultThemeVersion`、`showObjects`（`ST_Objects`：`all`/`placeholders`/`none`）、`updateLinks`（`ST_UpdateLinks`：`userSet`/`never`/`always`）及 13 个可选布尔标志：`showBorderUnselectedTables`、`filterPrivacy`、`promptedSolutions`、`showInkAnnotation`、`backupFile`、`saveExternalLinkValues`、`hidePivotFieldList`、`showPivotChartFilter`、`allowRefreshQuery`、`publishItems`、`checkCompatibility`、`autoCompressPictures`、`refreshAllConnections`。
- **`<fileVersion>`（ECMA-376 Part 1 §18.2.10，`CT_FileVersion`）**：全部属性可选（`appName`、`lastEdited`、`lowestEdited`、`rupBuild`、`codeName`），其中 `codeName` 为 `ST_Guid`（大写 32 位连字符大括号格式）。
- **`<workbookProtection>`（ECMA-376 Part 1 §18.2.29，`CT_WorkbookProtection`）**：Transitional 含旧式密码属性（`workbookPassword`、`workbookPasswordCharacterSet`、`revisionsPassword`、`revisionsPasswordCharacterSet`）；Strict 仅保留 `lockStructure`、`lockWindows`、`lockRevision` 与强哈希属性（`workbookAlgorithmName`、`workbookHashValue`、`workbookSaltValue`、`workbookSpinCount` 及 `revisions*` 对应项）。
- **`<externalReferences>`（ECMA-376 Part 1 §18.2.9、§18.2.8，`CT_ExternalReferences` / `CT_ExternalReference`）**：容器至少包含 1 条 `<externalReference r:id="..."/>`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

- **`<sheets>`、`<fileVersion>` 与 `<workbookPr>`**：在包含 3 种可见状态与 1 张图表工作表的[工作表与图表标签页样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)中，Excel 写出 `<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="11129"/>`、`<workbookPr defaultThemeVersion="202300"/>` 与以下 `<sheets>`：

```xml
<sheets>
  <sheet name="Summary" sheetId="1" r:id="rId1"/>
  <sheet name="HiddenSheet" sheetId="2" state="hidden" r:id="rId2"/>
  <sheet name="ChartTab" sheetId="4" r:id="rId3"/>
  <sheet name="VeryHiddenSheet" sheetId="3" state="veryHidden" r:id="rId4"/>
</sheets>
```

对应 `xl/_rels/workbook.xml.rels`：

- `rId1` → `.../relationships/worksheet` → `worksheets/sheet1.xml`
- `rId2` → `.../relationships/worksheet` → `worksheets/sheet2.xml`
- `rId3` → `.../relationships/chartsheet` → `chartsheets/sheet1.xml`
- `rId4` → `.../relationships/worksheet` → `worksheets/sheet3.xml`

观察结果：

- `visible` 状态省略 `state` 属性，`hidden` 与 `veryHidden` 显式写出。
- `ChartTab` 与普通工作表同处 `<sheets>` 内，必须按 `.rels` 关系 `Type` 区分 `worksheet` 与 `chartsheet`，不能仅凭 `<sheet>` 标签假定全部为普通工作表。
- `sheetId`、`rId` 与目标文件名编号（如 `rId4` → `worksheets/sheet3.xml`）不必连续，也不必按数值递增排列。
- **工作簿结构保护**：在[工作簿结构保护样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/structure-protection.xlsx)中设置密码保护工作簿结构并保存后，写出 `<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="..." workbookSaltValue="..." workbookSpinCount="100000" lockStructure="1"/>`（省略旧式 `workbookPassword`）。
- **外部工作簿引用**：在[外部链接样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/external-links.xlsx)中建立外部工作簿引用公式并保存后，在 `xl/workbook.xml` 中写出 `<externalReferences><externalReference r:id="rId2"/></externalReferences>`（详见[外部链接](./external-links.md)）。

### 非标准路径与 Strict OOXML 读取

- **非标准 Part 路径**：构造 `/_rels/.rels` 指向 `xl/custom-book.xml`、工作表指向 `worksheets/alpha.xml` 与 `worksheets/beta.xml` 的合成输入，Excel 无修复弹窗打开并完整读出工作表名称与单元格值。对该副本原位重存后，Excel 将路径规范化写回 `xl/workbook.xml`、`worksheets/sheet1.xml` 与 `worksheets/sheet2.xml`。
- **Strict OOXML 读取**：构造使用 `http://purl.oclc.org/ooxml/spreadsheetml/main` 与 `http://purl.oclc.org/ooxml/officeDocument/relationships`（含 `officeDocument` 与 `worksheet` Strict 关系 URI）的合成输入，Excel 无修复弹窗打开，读出工作表 `StrictTab`、`date1904 = true` 与单元格数值 `123`。

### `<sheets>` 顺序与 `state="visible"` 边界输入

- **显式 `state="visible"`**：输入中显式写 `state="visible"` 时，Excel 正常读取并在原位重存时将其省略。
- **文档顺序决定标签页顺序**：构造 `sheetId="10"`（`SecondIdFirst`）排在 `sheetId="2"`（`SmallerIdSecond`）之前的合成输入，Excel 对象模型读出的工作表顺序为 `[SecondIdFirst, SmallerIdSecond]`，重存后仍保持该顺序与原有 `sheetId`。

### `date1904` 日期基准读取与重存

| 输入 | Excel 对象模型读数（`date 1904`） | Excel 原位重存写出 |
| --- | --- | --- |
| `<workbookPr date1904="true"/>` | `true` | `<workbookPr date1904="1" defaultThemeVersion="202300"/>` |
| `<workbookPr date1904="1"/>`（Strict 合成输入） | `true` | 未实测 |
| `<workbookPr date1904="false"/>` | `false` | — |
| `<workbookPr date1904="0"/>` | `false` | — |
| 省略 `<workbookPr>` | `false` | — |
| Excel 原生设置 `date 1904 = false` 保存 | `false` | `<workbookPr defaultThemeVersion="202300"/>`（省略 `date1904`） |
| Excel 原生设置 `date 1904 = true` 保存 | `true` | `<workbookPr date1904="1" defaultThemeVersion="202300"/>` |

Excel 读取时同时接受 `xsd:boolean` 的文字形式（`true`/`false`）、数字形式（`1`/`0`）以及省略情形；写出时为 `false` 省略属性，为 `true` 统一写 `date1904="1"`。

## 未实测范围

Windows Excel、Excel for the Web、`dialogsheet`、旧版 Excel 4.0 宏表（`xlIntlMacrosheet` / `xlExcel4MacroSheet`）、Strict OOXML 写出（macOS Excel AppleScript 字典未暴露 `xlOpenXMLStrictWorkbook` 保存枚举，GUI 另存 Strict 格式未实测）、旧式 `workbookPassword` / `revisionsPassword` 属性、Strict `<workbookProtection>` 拒绝分支，以及 `<workbookPr>` 除 `date1904` 与 `defaultThemeVersion` 外的其余 16 个可选属性在 Excel 中的往返行为均未实测。
