# 工作簿入口（`xl/workbook.xml`）

工作簿入口 Part 通过根关系 `/_rels/.rels` 的 `officeDocument` 关系定位，规范不要求路径固定为 `xl/workbook.xml`。`<sheets>` 同时容纳普通工作表与图表工作表，标签页顺序由文档顺序决定，类型须按 `.rels` 关系 `Type` 区分；`<workbookPr>` 的 `date1904` 读取兼容 `true`/`false`/`1`/`0` 及省略，写出时仅在为 `true` 时输出 `date1904="1"`。

Excel for Mac 可无修复弹窗打开小数及其他非 `xsd:unsignedInt` 的 `workbookView/@tabRatio` 输入，重存时保留合法整数（如 `937`）而省略这些非法值。

## 规范

[ECMA-376 Part 1 §18.2.19](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 的 `CT_Sheet` 要求 `name` 为必填的 `ST_Xstring`。[MS-OI29500 §2.1.578](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ebf12ea5-2bb4-4af5-ab26-563f22d3f895) 补充 Office 要求页签名在任何区域下忽略大小写后唯一。上述条款和 XSD 未给出逐字符折叠表。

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
- **`<workbookView>`（[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.2.30、Part 1 与 Part 4 附录 A.2，`CT_BookView`）**：`tabRatio` 表示工作表标签栏与水平滚动条的比例（千分比）。Strict 与 Transitional 的 XSD 均声明该属性可选，类型为 `xsd:unsignedInt`，默认值为 `600`。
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

### 工作簿视图 tabRatio 边界输入读取与重存

[原生数据条样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-data-bars.xlsx)的 `xl/workbook.xml` 中只有一个 `<workbookView>`，未声明 `tabRatio`。每组从该 Transitional 母本单独复制，仅添加下表所列属性，用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)逐份打开、保存并关闭，按 SpreadsheetML 命名空间核对重存前后的属性。

| 输入 | 打开 | 重存后的属性 |
| --- | --- | --- |
| `tabRatio="937.1446608776012"` | 无修复弹窗 | 省略 |
| `tabRatio="937"` | 无修复弹窗 | `tabRatio="937"` |
| `tabRatio="0.5"` | 无修复弹窗 | 省略 |
| `tabRatio="-1"` | 无修复弹窗 | 省略 |
| `tabRatio="abc"` | 无修复弹窗 | 省略 |
| `tabRatio=""` | 无修复弹窗 | 省略 |

规范与 Excel 的读取行为不一致。除 `937` 外，五组输入均违反 `xsd:unsignedInt` 约束，Excel 均能静默打开。仅凭重存时省略属性无法判断打开时实际采用的比例。

## Excel for Mac 16.115.3（16.115.26112915，zh_CN）实测

### Unicode 名称匹配

macOS 27.2.1（26B131，arm64），系统区域 zh_CN，首选语言 zh-Hans-CN。以下均为 Transitional 工作簿，用 AppleScript 串行操作 Excel，在保存前读取 Data 的单元格值，保存后核对 `xl/workbook.xml` 与工作表公式和缓存。

**原生重命名**。在 Data 后依次将不同的空表命名为 `Kısa Kisa I İ i ß ss SS ẞ Σ σ ς Ä ä Ж ж`。Excel 接受 `Kısa`、`Kisa`、`I`、`İ`、`ß`、`Σ`、`Ä`、`Ж`，重存的 `sheet/@name` 保留原拼写。其余重命名均报 AppleScript 错误 -10006，表名维持原值。

**边界输入读取与重存**。用 openpyxl 3.1.3 创建 Data、Kısa（U+0131）、Kisa（U+0069），后两表 A1 分别为 101、102。在 Data!B1:B4 写入 `=INDIRECT("'Kısa'!A1")`，依次替换表名为 `Kısa`、`Kisa`、`KISA`、`KıSA`。[两种定义名称作用域](./defined-names.md#unicode-名称匹配)的输入均无修复弹窗打开，页签顺序和拼写不变，读数与缓存均为 101、102、102、101，字符串内的表名保持原样。[局部名称重存件](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/unicode-name-lookup.xlsx)脱敏后重开读数一致。

另建 Data 和下表各目标页签，用同一 INDIRECT 公式逐项查询。错误值取自重存缓存，AppleScript 对这两项返回空值。

| 目标页签 | 查询拼写 | A1 与命中缓存 |
| --- | --- | --- |
| I | I、i | 101（İ 和 ı 均为 `#REF!`） |
| ß | ß、ss、SS、ẞ | 102 |
| Σ | Σ、σ、ς | 103 |
| Ä | ä | 104 |
| Ж | ж | 105 |
| Straße | STRASSE、STRAẞE | 106 |
| οσ | ΟΣ、ος | 107 |

## 非标准活动页签与可见性

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.2.30 及两版 XSD 的 `CT_BookView` 将 `activeTab` 定义为 `unsignedInt`，[MS-OI29500 §2.1.587(c)](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/6cdbff1e-167a-4316-bdfe-387b87fc6e58) 将 Office 范围限制在 0–32766。§18.2.19 及 `ST_SheetState` 只列出 `visible`、`hidden`、`veryHidden`，未找到允许 `show` 的 Office 说明。

[Issue #354](https://github.com/dream-num/ooxml-inspector/issues/354) 的 ClosedXML 和 LibreOffice 测试文件分别含有以下声明。两个附件的应用标记均为 Microsoft Excel，仅凭标记无法确认这些属性由桌面 Excel 写出。

在 [Excel 原生行列样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/rows-and-columns.xlsx) 的两份独立副本上，每份只在 `xl/workbook.xml` 增加一个属性。Excel for Mac 16.118.1（16.118.26121929）均无恢复提示，分别读取对象模型后保存、关闭并比较 XML。

| 修改 | AppleScript 读数 | 重存结果 |
| --- | --- | --- |
| 首个 `workbookView` 增加 `activeTab="-1"` | 活动表为首表 `DefaultSheet` | 省略 `activeTab` |
| 首个 `sheet` 增加 `state="show"` | 可见性为 `sheet visible` | 省略 `state` |

另取同一母本，只把首个 `sheet` 的 `sheetId` 从 1 改为 0。相同版本的 Excel 在打开时提示尝试恢复，选择“否”，没有工作表读数和重存结果。

上述往返限于 Transitional 副本。附件原件只核对 XML，未在桌面打开。其他负索引和非标准可见性拼写未实测，缺少对应样本。

## 空页签关系标识

ECMA-376 Part 1 §18.2.19 的 `sheet` 通过 `r:id` 引用页签对应的 Part。Strict 和 Transitional XSD 的 `CT_Sheet` 都要求该属性，`ST_RelationshipId` 基于 `xsd:string`，空字符串无法指向有效的关系。

[Issue #354](https://github.com/dream-num/ooxml-inspector/issues/354) 的 Apache POI 测试文件中，第二个页签 `Module` 声明 `r:id=""`。包内只有首表的工作表关系和工作表文件。报告者记录 Excel 无提示打开。原件仅核对包内容，未在本机桌面打开。

另取 [Excel 原生行列样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/rows-and-columns.xlsx) 的 Transitional 副本，仅将 `xl/workbook.xml` 中第二个页签的 `r:id` 从 `rId2` 改为空字符串，保留原关系和目标文件。Excel for Mac 16.118.1（16.118.26121929）无恢复提示，AppleScript 读取到 `DefaultSheet` 和 `ColsAndRows` 两个工作表名。重存后第二个页签的 `r:id` 为 `rId2`，但 `xl/worksheets/sheet2.xml` 的 `dimension` 从 `A1:H8` 变为 `A1`，原有的 4 个 `c`、7 个 `row` 和 6 个 `col` 元素全部消失。未实测省略属性或 Strict 副本。

## 未实测范围

`tabRatio` 的 Strict 输入、其他词法及数值边界、对象模型读数和界面显示比例均未实测。

Unicode 名称匹配在其他区域和语言（含土耳其语）、Windows、网页版与 Strict 文件中未实测。样本不足以确定完整 Unicode 比较算法或区域差异。

Windows Excel、Excel for the Web、`dialogsheet`、旧版 Excel 4.0 宏表（`xlIntlMacrosheet` / `xlExcel4MacroSheet`）、Strict OOXML 写出（macOS Excel AppleScript 字典未暴露 `xlOpenXMLStrictWorkbook` 保存枚举，GUI 另存 Strict 格式未实测）、旧式 `workbookPassword` / `revisionsPassword` 属性、Strict `<workbookProtection>` 拒绝分支，以及 `<workbookPr>` 除 `date1904` 与 `defaultThemeVersion` 外的其余 16 个可选属性在 Excel 中的往返行为均未实测。
