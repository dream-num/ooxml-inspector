# 工作簿连接与查询设置

同一连接可同时声明数据库命令和 OLAP 设置。Excel for Mac 写出的定宽连接可以同时带有逗号分隔标记。首个定宽字段可省略起始位置，后续字段记录从零开始的字符位置。指定编码时，重存文件可能丢失原先的字符集名称。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §12.3.4 规定工作簿通过隐式关系指向包内唯一的连接 Part，整个包最多一份。关系类型以 `/connections` 结尾。Strict 和 Transitional 分别使用各自的 OfficeDocument 关系与 SpreadsheetML 主命名空间。

### 连接声明

Part 1 §18.13.1–2 与两版 `sml.xsd` 的 `CT_Connections`、`CT_Connection` 给出以下约束。

- 根元素 `connections` 至少包含一个 `connection`。每项依次允许 `dbPr`、`olapPr`、`webPr`、`textPr`、`parameters`、`extLst` 各一次。
- `id` 和 `refreshedVersion` 必填，分别为 `unsignedInt` 和 `unsignedByte`。ID 和名称各自唯一，正文未说明名称大小写的比较方式。名称、说明、源文件、连接文件和单点登录标识为 `ST_Xstring`。正文描述已删除的条目仅含名称和删除标记，两版 XSD 都没有为此豁免必填属性。
- `interval` 以分钟计，默认为 0。`reconnectionMethod` 的正文列出 1、2、3，两版 XSD 均为 `unsignedInt`，默认为 1。`minRefreshableVersion` 为 `unsignedByte`，默认为 0。布尔属性均默认为假。`credentials` 可取 `integrated`（默认）、`none`、`stored` 或 `prompt`。
- `type` 为 `unsignedInt`。正文列出 1–8，6 表示文本。[MS-OI29500 §2.1.829](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/248127ad-505d-4b14-839c-a425b8821352) 将 8 和 9 列为保留值，另要求 Excel 的名称和类型必填、刷新间隔不超过 32767。两版 XSD 中名称和类型均可选，间隔为 `unsignedInt`。[MS-XLSX §2.6.91](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e2c29e60-0c7f-4f55-b4fd-0cad215e6bb9) 的数据模型扩展还使用 100–103。

### 数据库与 OLAP

Part 1 §18.13.3、§18.13.5 及两版 `sml.xsd` 中，`dbPr` 必须声明 `connection`，与可选的 `command`、`serverCommand` 同为 `ST_Xstring`。`commandType` 为 `unsignedInt`，默认 2。正文的 OLE DB 示例中，1–5 依次表示多维数据集、SQL、表名、由提供方解释和基于 Web 的列表查询。[Microsoft Support 的连接属性说明](https://support.microsoft.com/en-us/excel/connection-properties)还区分命令类型和命令文本。

正文描述的 OLAP 连接同时有 `dbPr` 和 `olapPr`。两版 XSD 允许两者独立省略。`olapPr` 的 `local` 和 `sendLocale` 默认假，`localRefresh` 及四个服务器格式开关默认真。`localConnection` 是可选字符串，`rowDrillCount` 是可选的 `unsignedInt`。

[MS-OI29500 §2.1.830](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/200d01b9-e947-4e61-a655-1aae98327daa) 将数据库连接串限制为 65535 个字符。[§2.1.831](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/8ad37bc5-93b2-49a6-bfdc-6dd280f6ace9) 要求 `local` 为真时提供 `localConnection`，将 `rowDrillCount` 限制在 1–1048576。

### Web 查询与参数

Part 1 §18.13.4、§18.13.6–9、§18.13.13、§18.18.41、§18.18.54 给出了以下声明的含义。Strict 与 Transitional 的 XSD 在这些声明上相同。

- `webPr` 的布尔开关默认假。`htmlFormat` 可选 `none`（默认）、`rtf` 或 `all`。可选的 `tables` 至少有一项，`m` 标记缺失的表，`s` 和 `x` 分别以必填的 `v` 声明表名和无符号整数索引。三类表项可交错重复。
- `parameters` 至少有一个 `parameter`，与 `tables` 一样可声明无符号计数 `count`。[参数查询](https://support.microsoft.com/en-us/excel/customize-a-parameter-query)可提示输入、使用固定值或引用单元格，`parameterType` 分别为 `prompt`（默认）、`value`、`cell`。`refreshOnChange` 默认假。`sqlType` 默认 0，与 `integer` 均为有符号 32 位整数。
- 正文期望固定值仅使用 `boolean`、`double`、`integer`、`string` 中的一个，XSD 将四项分别声明为可选属性。[XML Schema §3.2.5](https://www.w3.org/TR/xmlschema-2/#double) 还允许 `INF`、`-INF` 和 `NaN`。用 lxml 6.1.1 校验只含一个参数的连接（`id="1" refreshedVersion="8"`，仅修改 `parameters/parameter` 的 `double` 属性），两版 XSD 均接受 `1e309`、`-1e309`、`-0` 和 `NaN`，拒绝 `Infinity`、`0x10`。

[MS-OI29500 §2.1.832](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/26f1dd20-2d7b-429f-a069-4235248a851a) 要求单元格参数具备非空的公式表达式，限制参数名称和字符串各 255 个字符、提示语 65535 个字符。[§2.1.833](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a88f2250-3afe-4d50-bec5-46158f10b928) 将 HTML 表名限制为 255 个字符。[§2.1.837](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/80e7f538-9522-414b-bb21-b06f6fa50e8c) 限制 URL 为 1–230 个字符，未删除的连接必须指定 URL，已删除的非 XML 查询不得指定 URL。上述长度和条件均未写入两版 XSD。

### 文本设置

Part 1 §18.13.10–12 与两版 `sml.xsd` 的 `CT_TextPr`、`CT_TextFields`、`CT_TextField` 规定如下。

- `textPr` 可含一个 `textFields`，该容器至少包含一个 `textField`。可选的 `count` 默认 1。`position` 是定宽字段的零基起始位置，默认 0。`type` 默认 `general`，还可为 `text`、`skip`、`MDY`、`DMY`、`YMD`、`MYD`、`DYM`、`YDM` 或 `EMD`。
- `prompt`、`delimited`、`tab` 默认真，空格、逗号、分号和连续分隔符开关默认假。`firstRow` 默认 1，与计数及位置同为 `unsignedInt`。`sourceFile` 默认空字符串。正文将自定义分隔符限定为单字符，也期望小数和千位分隔符各一个字符，后两者默认为句点和逗号。`qualifier` 可取 `doubleQuote`（默认）、`singleQuote`、`none`。
- `fileType` 可取 `win`（默认）、`mac`、`dos`、`lin`、`other`。正文要求在它与字符集或代码页之间择一。`characterSet` 是 IANA 字符集名称或别名。Part 4 §15.6.1 为 Transitional 增加 `codePage`，类型为 `unsignedInt`，默认 1252，存在字符集时应忽略代码页。Strict XSD 没有此属性。
- Strict 与 Transitional 的 `CT_TextPr` 都把 `decimal`、`thousands`、`delimiter` 声明为可选 `ST_Xstring`，没有单字符长度限制。`fileType` 和 `characterSet` 分别为可选的 `ST_FileType` 和 `xsd:string`，XSD 没有互斥约束。
- [MS-OI29500 §2.1.836](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/338ef330-3d80-4c38-888d-bd770a0659f6) 另要求 Excel 的文本设置包含字段集合，关闭提示时提供源文件。该节记录了定宽模式下分隔符开关的处理，并针对 Office 2010 记载了不同于 Part 4 的编码优先级。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[公式母本](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)副本上用 VBA [QueryTables.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.querytables.add) 从 G1 导入本地 `regions.txt`。文件三行依次为 `Region,Sales`、`East,32`、`West,57`。查询名为 `RegionSales`，使用逗号分隔，关闭后台刷新和打开时刷新。在 Excel 打开并关闭源文本后，同步刷新返回真。将源路径替换为 `/fixture/regions.txt`，在两个独立副本上用 AppleScript 修改查询表属性，保存前均未再次刷新。

| 样张与操作 | 写出的 `textPr` 与字段 |
| --- | --- |
| [分隔符](../../../packages/xlsx/tests/fixtures/excel-native/workbook/connection-delimited.xlsx) 从第二行开始，关闭制表符和逗号，开启分号与连续分隔符，列格式设为文本和常规 | `firstRow="2" tab="0" semicolon="1" consecutive="1"`，省略 `delimited`。两个字段只有第一个声明 `type="text"` |
| [固定宽度](../../../packages/xlsx/tests/fixtures/excel-native/workbook/connection-fixed-width.xlsx) 设置列宽 4、3，列格式设为文本、跳过和常规 | `delimited="0" comma="1"`。三个字段的 `position` 依次省略、4、7，`type` 依次为 `text`、`skip`、省略 |

两份文件的连接均为 `id="1" name="regions" type="6" refreshedVersion="8" saveData="1"`，还带有 `http://schemas.microsoft.com/office/spreadsheetml/2017/revision16` 命名空间的 `uid`。`prompt="0"` 和源路径写在 `textPr` 上。清理作者和绝对目录后重开，查询名仍为 `RegionSales`，打开时刷新为假，起始行分别为 2 和 1，列格式与设置一致。G1:H3 保留最初导入的数据。重存前后 `xl/connections.xml` 与 `xl/queryTables/queryTable1.xml` 分别逐字节相同。

### 边界输入读取与重存

**重连方式与正文不一致**。在分隔符样张的副本上只改 `connection.reconnectionMethod`，不刷新数据。输入 1 时重存省略该属性，3 和 4 均保留。输入 `04` 后，[重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/connection-reconnect.xlsx)写为 4。将输入 4 的输出再次保存，数值仍为 4。输入 0 时 Excel 提示恢复，选择“否”，没有重存文件。

只改变分隔符样张的 `textPr` 编码声明。每组用独立副本打开，读取查询表的 `text file platform` 后保存，均未刷新。

| 合成输入增加的属性 | 对象模型读数 | 重存保留的编码属性 |
| --- | --- | --- |
| `fileType="mac"` | 1 | `fileType="mac"` |
| `fileType="mac" codePage="65001"` | 40 | `fileType="mac" codePage="65001"` |
| `characterSet="UTF-8"` | 2 | 无 |
| `codePage="65001"` | 40 | `codePage="65001"` |
| `characterSet="UTF-8" codePage="65001"` | 40 | `codePage="65001"` |

以上结果仅说明属性读数与重存差异。另用 openpyxl 3.1.3 分别另存两份原生样张，输出包中均未找到上述连接与查询表文件。

**删除连接与查询表**。在分隔符样张的独立副本中，AppleScript 直接删除工作簿连接返回错误 `-50`。改为删除唯一的查询表后，该表的查询表数量降为 0，保存文件中不再有 `xl/connections.xml` 和查询表文件。

另取三份副本，分别将原连接替换为 `<connection name="Old" deleted="1"/>`、在原连接之后追加同一条目、追加时再补上 `id="2" refreshedVersion="8"`。三份文件打开时均提示恢复，选择“否”，没有重存件。补齐两项属性也触发提示，无法仅凭这组实验确定原因。

## 公开文件核对与合成输入

[微软零售分析示例](https://learn.microsoft.com/en-us/power-bi/create-reports/sample-retail-analysis)的 [Excel 工作簿](https://github.com/microsoft/powerbi-desktop-samples/blob/main/powerbi-service-samples/Retail%20Analysis%20Sample-no-PV.xlsx)（SHA-256 为 `82f07475d5980321a1ce20b495cbd2ac2d26fe1ec13bf02ff405d7c4f704217c`）含两项连接。解压检查 `xl/connections.xml`，第一项类型为 100，仅有扩展列表。第二项类型为 5，依次有 `dbPr`、`olapPr` 和扩展列表。`dbPr` 声明连接串、命令及 `commandType="1"`，`olapPr` 只声明 `sendLocale="1"` 和 `rowDrillCount="1000"`。该文件的生成环境未核实。

下列合成输入可在分隔符样张的 `xl/connections.xml` 末尾、根结束标签前插入。第一项沿用公开文件的属性组合并替换连接内容。第二项用占位地址组合表名、缺失项、索引和单元格参数。

```xml
<connection id="2" type="5" refreshedVersion="8">
  <dbPr connection="Data Source=sample" command="Cube" commandType="1"/>
  <olapPr sendLocale="1" rowDrillCount="1000"/>
</connection>
<connection id="3" type="4" refreshedVersion="8">
  <webPr url="https://example.invalid/" htmlTables="1">
    <tables count="3"><s v="Sales"/><m/><x v="2"/></tables>
  </webPr>
  <parameters><parameter parameterType="cell" cell="Sheet1!$C$1"/></parameters>
</connection>
```

## 未实测范围

空串及多字符分隔符、`fileType` 与 `characterSet` 并存的打开提示和重存结果未实测。现有文本导入样张携带外部连接，本轮未在桌面打开这些改写副本。离线输入可在分隔符样张的 `xl/connections.xml` 中分别给 `textPr` 增加 `delimiter="||"`、`decimal=""`、`thousands="ab"` 或 `fileType="mac" characterSet="UTF-8"`。此前对 `codePage` 的重存观察不覆盖这些组合。

本机 Excel 有其他工作簿的模态窗口，未实测新增合成输入的打开与重存、参数属性并存或上述 Office 限制的边界行为。未访问外部数据源。

未实测 Windows、Web、Strict 原生写出、直接删除连接后保留删除标记的原生写出、数据库与网络数据源、数据模型扩展、其他区域设置及更改导入设置后的实际刷新和字符解码结果。
