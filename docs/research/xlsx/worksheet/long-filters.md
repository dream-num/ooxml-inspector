# 工作表与表格的长文本筛选

Excel for Mac 可以在两处写出长文本的选择与回退分支。单个长值和自定义双条件的分支位于 `filterColumn` 下。长短值并选时，分支位于 `filters` 下，回退中只剩短值。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.2.2–3、§18.3.2.6–8 及 Part 1、Part 4 的 `sml.xsd` 规定，`filterColumn` 至多有一个条件区块。`filters` 中的 `filter` 先于 `dateGroupItem`。`customFilters` 包含一到两个 `customFilter`。Part 3 §10.2.1–3 要求 `mc:AlternateContent` 含一个或多个 `mc:Choice`，末尾可有一个 `mc:Fallback`。每个 `Choice` 的 `Requires` 列出该处已绑定的命名空间前缀。

[MS-XLSX 2026-11-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-XLSX/%5bMS-XLSX%5d-261118.docx) §2.2.4.5、§2.2.4.10、§2.2.4.12 分别规定透视表、表格和工作表中的扩展位置。下表列出正文描述的配对。`x14` 代表 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`，无前缀的筛选元素使用宿主的 SpreadsheetML 命名空间。

| 分支位置 | 选择内容 | 回退内容 |
| --- | --- | --- |
| `filterColumn` | `filters` 中用 `x14:filter` 表示值 | `customFilters` |
| `filterColumn` | `x14:customFilters` | `customFilters` 或省略 |
| `filters` | `x14:filter` | `filter` 或省略 |

上述列级回退未列出标准 `filters`。在 ECMA-376 Part 1 和 Part 4 的 `CT_FilterColumn` 中，`filters` 与 `customFilters` 均可单独作为列条件。`CT_Filters` 允许零到多个 `filter`，随后可有零到多个 `dateGroupItem`。

[MS-XLSX] §2.4.30–31、§2.6.58–60 和 §5.4 定义了这两类扩展条件。`x14:filter` 和 `x14:customFilter` 的 `val` 均为可选的 `ST_Xstring`。正文要求少于 65536 个字符，XSD 没有单独的长度限制。`x14:customFilters` 含一到两个 `x14:customFilter`，`and` 默认假，子项的 `operator` 默认 `equal`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在[表格母本](../../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)的独立副本中，用 AppleScript 同时筛选表格 `A1:B3` 和工作表区域 `D1:D3` 的首列。A2 和 D2 填入 `Sample` 加重复的小写 x。对照 `xl/tables/table1.xml` 与 `xl/worksheets/sheet1.xml`，同一输入在两处的筛选写法一致。

| 条件 | 写出结果 |
| --- | --- |
| 等于 255 个 ASCII 字符 | 直接写标准 `filters/filter` |
| [等于 256 个字符](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/long-filter.xlsx)或 276 个字符 | 列级选择中有一个 `x14:filter`。标准回退含两个自定义条件，分别是空串和不等于单个空格 |
| [大于等于 256 字符的文本且不等于 Beta](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/long-custom-filters.xlsx) | 列级选择写出 `x14:customFilters and="1"`，没有回退 |
| [等于 256 字符的文本或 Beta](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/long-mixed-filters.xlsx) | 在 `filters` 内声明分支。选择含两个 `x14:filter`，回退只有标准 `filter val="Beta"` |

以上五份脱敏副本再次打开并保存后，表格与工作表 XML 均逐字节相同。255 到 256 的变化只描述这些 ASCII 输入的写出行为。

### 边界输入读取与重存

以下合成输入各用独立副本，只修改 `xl/worksheets/sheet1.xml`。

- **列级回退**。将单个长值样张中 `mc:Fallback` 的内容分别替换为 `<filters blank="1"/>` 和 `<filters><filter val="Beta"/></filters>`。两份均无修复提示。重存后选择分支仍含原长值，回退均改写为原生样张中的两个自定义条件。
- **值列表顺序**。在长值与 Beta 并选的样张中，紧挨 `mc:AlternateContent` 前后分别插入 `<filter val="Start"/>` 和 `<filter val="End"/>`。打开时提示恢复，选择“否”，未重存。仅凭这一组合无法确定提示是否由排列顺序引起。
- **值长度**。分别用单个长值和自定义双条件样张制备副本，只将工作表上首个 x14 条件的 `val` 换成 65535 或 65536 个大写 A。四份文件打开时均提示恢复，选择“否”，没有重存件。正文范围内的 65535 也触发提示，这组实验无法确定 Excel 的接收上限。

## 未实测范围

未实测 Windows、网页版、原生 Strict、透视表中的长文本筛选、非 ASCII 文本的切换位置和其他长度边界。
