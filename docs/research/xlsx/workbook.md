# SpreadsheetML Workbook 结构规范与 Excel 实测记录

本文档记录 `.xlsx` 工作簿入口（`workbook.xml`）相关的 ECMA-376 规范条款与 Microsoft Excel 实测结果，内容与具体代码实现无关。

- **实测环境**：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- **未实测范围**：Windows Excel、Excel for the Web、macOS Excel GUI 另存 Strict OOXML 写出格式、`dialogsheet` 与旧版 Excel 4.0 宏表（`xlIntlMacrosheet` / `xlExcel4MacroSheet`）。

---

## 1. 工作簿 Part 定位与命名空间

### 规范条款
- **ECMA-376 Part 1 §12.3.23（Workbook Part）**：工作簿主 Part 通过包级根关系 `/_rels/.rels` 中的 `officeDocument` 关系定位，规范未强制路径必须为 `/xl/workbook.xml`。
- **ECMA-376 Part 1 §18.2.27（`workbook`）**：根元素为 `workbook`。
- **Transitional 与 Strict 命名空间与关系 URI**：
  - SpreadsheetML 主命名空间：
    - Transitional：`http://schemas.openxmlformats.org/spreadsheetml/2006/main`
    - Strict：`http://purl.oclc.org/ooxml/spreadsheetml/main`
  - 关系属性命名空间（用于 `<sheet r:id="..."/>`）：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships`
  - 关系类型 URI（`officeDocument`、`worksheet`、`chartsheet`、`sharedStrings` 等）：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/<type>`
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/<type>`

### Excel 实测（Mac Excel `16.115.3`）
- **非标准 Part 路径读取**：构造 `/_rels/.rels` 指向 `xl/custom-book.xml`、工作表指向 `worksheets/alpha.xml` 与 `worksheets/beta.xml` 的样张，Excel 无修复弹窗正常打开并完整读出工作表名称与单元格值。对该样张副本原位重存后，Excel 将路径规范化写回 `xl/workbook.xml`、`worksheets/sheet1.xml` 与 `worksheets/sheet2.xml`。
- **Strict OOXML 读取**：构造使用 `http://purl.oclc.org/ooxml/spreadsheetml/main` 与 `http://purl.oclc.org/ooxml/officeDocument/relationships`（含 `officeDocument` 与 `worksheet` Strict 关系 URI）的样张，Excel 无修复弹窗正常打开，正确读出工作表 `StrictTab`、`date1904 = true` 与单元格数值 `123`。
- **Strict OOXML 写出**：`未实测`（macOS Excel AppleScript 字典未暴露 `xlOpenXMLStrictWorkbook` 保存枚举）。

---

## 2. `<sheets>` 与 `<sheet>`（顺序、工作表类型与可见状态）

### 规范条款
- **ECMA-376 Part 1 §18.2.20（`sheets`）与 §18.2.19（`sheet`）**：`<sheets>` 按标签页显示顺序包含一组 `<sheet>` 元素，必填属性为 `name`、`sheetId` 与 `r:id`，可选属性为 `state`。
- **ECMA-376 Part 1 §18.18.68（`ST_SheetState`）**：`state` 取值范围为 `visible`、`hidden`、`veryHidden`，省略时默认为 `visible`。
- **ECMA-376 Part 1 §12.3.2（Chartsheet Part）与 §12.3.24（Worksheet Part）**：图表工作表（`chartsheet`）与普通工作表（`worksheet`）共享 `<sheets>` 列表，通过 `workbook.xml.rels` 中对应 `r:id` 的关系 `Type` 与目标 Part 的 `ContentType` 区分。

### Excel 实测（Mac Excel `16.115.3`）
1. **Excel 原生写出（含 3 种可见状态与 1 张图表工作表）**：
   实测由 Excel 写出的 `xl/workbook.xml` 片段：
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

   观察到的关键事实：
   - `visible` 状态在 Excel 写出时**省略 `state` 属性**；`hidden` 与 `veryHidden` 显式写出。
   - 输入中显式写 `state="visible"` 时，Excel 正常读取并在原位重存时将其省略。
   - `ChartTab` 与普通工作表同处 `<sheets>` 内，必须按 `.rels` 关系 `Type` 区分 `worksheet` 与 `chartsheet`，不能仅凭 `<sheet>` 标签假定全部为普通工作表。
   - `sheetId` 与 `rId`、目标文件名编号（如 `rId4` → `worksheets/sheet3.xml`）不必连续，也不必按数值递增排列。

2. **标签页顺序由 `<sheets>` 文档顺序决定**：
   构造 `sheetId="10"`（`SecondIdFirst`）排在 `sheetId="2"`（`SmallerIdSecond`）之前的样张，Excel 对象模型读出的工作表顺序为 `[SecondIdFirst, SmallerIdSecond]`，重存后仍保持该顺序与原有 `sheetId`。

---

## 3. `<workbookPr>` 与 `date1904` 日期基准

### 规范条款
- **ECMA-376 Part 1 §18.2.28（`workbookPr`）**：`date1904` 为 `xsd:boolean`（合法字面量包括 `1`、`0`、`true`、`false`），省略时默认 `false`（使用 1900 日期系统）；为 `true` 时使用 1904 日期系统。

### Excel 实测（Mac Excel `16.115.3`）

| 样张输入 | Excel 对象模型读数（`date 1904`） | Excel 原位重存写出 |
| --- | --- | --- |
| `<workbookPr date1904="true"/>` | `true` | `<workbookPr date1904="1" defaultThemeVersion="202300"/>` |
| `<workbookPr date1904="1"/>`（Strict 样张） | `true` | `未实测` |
| `<workbookPr date1904="false"/>` | `false` | — |
| `<workbookPr date1904="0"/>` | `false` | — |
| 省略 `<workbookPr>` | `false` | — |
| Excel 原生设置 `date 1904 = false` 保存 | `false` | `<workbookPr defaultThemeVersion="202300"/>`（省略 `date1904`） |
| Excel 原生设置 `date 1904 = true` 保存 | `true` | `<workbookPr date1904="1" defaultThemeVersion="202300"/>` |

结论：Excel 读取时同时接受 `xsd:boolean` 的文字形式（`true`/`false`）与数字形式（`1`/`0`）以及省略情形；写出时为 `false` 省略属性，为 `true` 统一写 `date1904="1"`。

---

## 4. `<fileVersion>`、`<workbookProtection>`、`<externalReferences>` 与 `<workbookPr>` 其余属性

### 规范条款
- **ECMA-376 Part 1 §18.2.10（`CT_FileVersion`）**：全部属性可选（`appName`、`lastEdited`、`lowestEdited`、`rupBuild`、`codeName`），其中 `codeName` 为 `ST_Guid`（大写 32 位连字符大括号格式）。
- **ECMA-376 Part 1 §18.2.28（`CT_WorkbookPr`）**：除 `date1904`/`codeName`/`defaultThemeVersion` 外，还包含 `showObjects`（`ST_Objects`：`all`/`placeholders`/`none`）、`updateLinks`（`ST_UpdateLinks`：`userSet`/`never`/`always`）及 13 个可选布尔标志（`showBorderUnselectedTables`、`filterPrivacy`、`promptedSolutions`、`showInkAnnotation`、`backupFile`、`saveExternalLinkValues`、`hidePivotFieldList`、`showPivotChartFilter`、`allowRefreshQuery`、`publishItems`、`checkCompatibility`、`autoCompressPictures`、`refreshAllConnections`）。
- **ECMA-376 Part 1 §18.2.29（`CT_WorkbookProtection`）**：Transitional 含旧式密码属性（`workbookPassword`/`workbookPasswordCharacterSet`/`revisionsPassword`/`revisionsPasswordCharacterSet`），Strict 仅保留 `lockStructure`/`lockWindows`/`lockRevision` 与强哈希属性（`workbookAlgorithmName`/`workbookHashValue`/`workbookSaltValue`/`workbookSpinCount` 及 `revisions*` 对应项）。
- **ECMA-376 Part 1 §18.2.9 / §18.2.8（`CT_ExternalReferences` / `CT_ExternalReference`）**：容器至少包含 1 条 `<externalReference r:id="..."/>`。

### Excel 实测（Mac Excel `16.115.3`）
- **`excel-native/workbook/sheets-and-chart-tabs.xlsx`**：Excel 原生写出 `<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="11129"/>` 与 `<workbookPr defaultThemeVersion="202300"/>`。
- **`excel-native/workbook/structure-protection.xlsx`**：通过 Excel 原生设置密码保护工作簿结构并保存后，写出 `<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="..." workbookSaltValue="..." workbookSpinCount="100000" lockStructure="1"/>`（省略旧式 `workbookPassword`）。
- **`excel-native/workbook/external-links.xlsx`**：通过 Excel 原生建立外部工作簿引用公式并保存后，在 `xl/workbook.xml` 中写出 `<externalReferences><externalReference r:id="rId2"/></externalReferences>`（详见 [external-links.md](./external-links.md)）。
- **未实测范围**：旧式 `workbookPassword` / `revisionsPassword` 属性、Strict `<workbookProtection>` 拒绝分支、`<workbookPr>` 除 `date1904`/`defaultThemeVersion` 外的其余 16 个可选属性在本机 Mac Excel 中的往返行为未实测。
