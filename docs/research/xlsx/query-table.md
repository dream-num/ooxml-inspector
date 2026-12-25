# 查询表的关联路径与刷新信息

Excel for Mac 从本地文本导入数据后，工作表直接关联查询表。即使文件里没有表格定义和刷新字段，查询表仍可记录连接 ID 和刷新选项。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §12.3.14 规定每个表格最多有一个查询表，目标须在包内。该节称表格到查询表的关系为隐式，§12.3.21 将它列为显式。§12.3.24 还允许工作表直接以隐式关系关联查询表。关系类型以 `/queryTable` 结尾，Strict 与 Transitional 分别使用各自的 OfficeDocument 关系命名空间。

§18.12.1–6、§18.18.39 与两版 `sml.xsd` 明确了以下结构。

- `queryTable` 的 `name` 和 `connectionId` 必填，类型分别为 `ST_Xstring` 和 `unsignedInt`。可选的 `queryTableRefresh` 排在可选的 `extLst` 前。`growShrinkType` 只允许 `insertDelete`、`insertClear`、`overwriteClear`，默认值为 `insertDelete`。
- `queryTableRefresh` 必须包含一个 `queryTableFields`，随后依次允许一个 `queryTableDeletedFields`、`sortState` 和 `extLst`。`minimumVersion` 为 `unsignedByte`，`nextId` 和两侧未绑定列数为 `unsignedInt`。
- 字段集合可为空，删除集合至少含一个有 `name` 的 `deletedField`。两个集合的 `count` 都可以省略。§18.12.4 将字段的必填 `id` 和可选 `name` 分别描述为唯一标识和唯一名称。字段可带 `extLst`。
- 两版 XSD 的 `CT_QueryTable` 把 `backgroundRefresh` 和 `firstBackgroundRefresh` 声明为可选布尔值。`CT_QueryTableField` 的 `dataBound`、`clipped`、`rowNumbers`、`fillFormulas` 也是独立的可选布尔值。XSD 没有下列组合限制。
- [MS-OI29500 §2.1.826](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ad7e94cb-f93d-4062-9e70-59f03c10f5cb) 要求 `firstBackgroundRefresh` 为真时 `backgroundRefresh` 也为真。[§2.1.827](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fef88e81-fa60-46b0-9fd9-8578a18088b2) 要求字段的 `clipped` 或 `rowNumbers` 为真时 `dataBound` 为真，`fillFormulas` 为真时 `dataBound` 为假。`backgroundRefresh` 和 `dataBound` 均默认为真。
- 两版 XSD 均接受空查询表名称及零连接 ID。Office 另要求名称非空且短于 256 字符、连接 ID 为正且指向有效连接。[§2.1.828](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/cd1089f6-b04b-458f-8077-489b116b61ba) 还限制版本、未绑定列数和下一字段 ID。以上 Office 额外限制未逐项实测。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[公式母本](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)的副本中，用 VBA [QueryTables.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.querytables.add) 从 G1 导入本地文本。三行依次为 `Region,Sales`、`East,32`、`West,57`。名称设为 `RegionSales`，使用逗号分隔，关闭后台刷新和打开时刷新。

仅添加对象后保存，未见查询表或连接文件。第一次同步刷新报 1004，提示找不到文本文件。用 Excel 打开并关闭源文本后，再通过 AppleScript 同步刷新返回真。G1:H3 读到两列表头和两行数据。[原生样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/local-text-query.xlsx)中有以下声明。

- `sheet1.xml.rels` 直接指向 `../queryTables/queryTable1.xml`。工作表没有 `tableParts`。工作簿局部名称 `RegionSales` 指向 `Sheet1!$G$1:$H$3`。
- 查询表写出 `connectionId="1"`、`backgroundRefresh="0"`、`autoFormatId="0"` 和六项格式开关，省略 `refreshOnLoad` 与 `queryTableRefresh`。另有 `http://schemas.microsoft.com/office/spreadsheetml/2017/revision16` 命名空间的 `uid` 属性。
- 将源路径脱敏为 `/fixture/regions.txt` 后重开，查询表数量为 1，类型为文本导入，打开时刷新为假，结果仍在。重存后工作表关系文件、查询表和连接文件的 XML 字节不变。

### 边界输入读取与重存

在原生样张的查询表内加入 `queryTableRefresh nextId="3"` 和两个字段，ID 为 1、2，名称为 Region、Sales。此后各组均从该输入独立修改，关闭打开时刷新。

| 合成输入 | 重存结果 |
| --- | --- |
| 只加入刷新信息 | 两个字段和顺序保留 |
| 加入 `growShrinkType="overwriteClear"`、`adjustColumnWidth="0"` 和 `refreshOnLoad="0"` | 前两项保留，最后一项省略 |
| 加入已删除字段 Tax，声明数量为 1 | 删除记录及计数保留 |
| 加入 G2:H3 的排序声明，条件区域 H2:H3 | 两处区域保留 |

另将同一文本查询改由 G1:H3 的表格定义关联，在表列和查询字段间补上对应 ID。Excel 提示尝试恢复，选择“否”，没有重存结果。此样例无法证明其他数据源的表格关联行为。

## openpyxl 3.1.3 实测

对原生样张调用 `load_workbook` 后另存，输出中没有查询表、工作表关系文件或连接文件。

## 未实测范围

上述 Office 开关限制对应的修复提示与重存结果未实测。文本导入母本携带外部连接，本轮未在桌面打开改写副本。离线输入可在已有 `backgroundRefresh="0"` 的查询表上增加 `firstBackgroundRefresh="1"`。字段场景可在 `queryTableFields` 内分别构造 `dataBound="0"` 配合 `clipped="1"` 或 `rowNumbers="1"`，以及 `fillFormulas="1"` 配合 `dataBound` 省略或显式为真，每个字段保留独立的 `id`。

未实测 Windows 和 Web 版 Excel、Strict 原生写出、数据库或网络数据源、表格关联的成功重存以及刷新时执行排序和恢复字段的效果。
