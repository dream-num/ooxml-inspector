# 工作表区域引用的整行、整列和绝对标记

Excel for Mac 读取保护区域、标准数据验证和忽略错误的 `sqref` 时接受整行与整列简写。重存时补齐网格边界，保护区域中的其他区域仍保留。

## 规范

[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.3.1.71、§18.3.1.51、§18.3.1.32 分别规定 [protectedRange、ignoredError](extra-blocks.md) 与 [dataValidation](hyperlinks-dv-tables.md) 的声明。三者均要求 `sqref`。Strict 与 Transitional 的 `sml.xsd` 均将 `ST_Sqref` 定义为 `ST_Ref` 列表。§18.18.62 的正文未明确端点写法，XSD 的字符串类型未限制此类简写。[MS-OI29500 §2.1.1090](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/fe7f7a7d-5ec7-41f8-8631-3ac7884f0883) 要求单格或由两个单元格端点构成的区域，Excel 实际读取范围更宽。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 边界输入读取与重存

用 XlsxWriter 3.2.9 创建一个 Transitional 工作簿，依表中顺序为每个输入新建一张空工作表，调用一次对应方法（`ref` 为输入字符串）。打开独立副本，无修复提示。保存并关闭后逐表比较工作表 XML。

| 元素与生成方法 | 输入 | 重存 sqref | 其他声明 |
| --- | --- | --- | --- |
| protectedRange，`unprotect_range(ref, 'InputArea')` | `B:B`、`3:5`、`A1 B:B` | `B1:B1048576`、`A3:XFD5`、`A1 B1:B1048576` | 均保留名称 InputArea |
| dataValidation，`data_validation('A1', {'validate':'integer', 'criteria':'>', 'value':0, 'multi_range':ref})` | `B:B`、`3:5` | `B1:B1048576`、`A3:XFD5` | 保留 whole、greaterThan 和 formula1 文本 0，新增 xr:uid |
| ignoredError，`ignore_errors({'number_stored_as_text':ref})` | `B:B`、`3:5` | `B1:B1048576`、`A3:XFD5` | 均保留 numberStoredAsText="1" |

保存前通过 AppleScript 读取各单元格的 `validation.formula1`。整列规则在 B1、B2、B1048576 返回 0，在 A1、C2 返回 missing value。整行规则在 A3、XFD5 返回 0，在 B2、A6 返回 missing value。

## Excel for Mac 16.118.1（16.118.26121929）实测

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.18.76 将 `ST_Sqref` 定义为 `ST_Ref` 列表。以下还涉及 §18.3.1.18、§18.3.1.76 的列表和 §18.3.1.30、§18.3.1.47、§18.3.1.54 的单个区域。XSD 没有用模式限制 `$` 的位置。[工作表使用范围](dimension.md)另有明确的正文限制。

每个对照和变体均为独立的 Transitional 副本。除合并区域、数据验证用 `xl/worksheets/sheet2.xml` 外，均用 `xl/worksheets/sheet1.xml`。取第一个同名元素，先确认对照能保留，再只改目标属性。以下各例均无修复提示。打开后读取所在工作表的已用区域，重存、关闭并核对 XML。各变体与相应对照读数一致。

| 母本与目标 | 对照值 | 已用区域 | 输入 → 重存 |
| --- | --- | --- | --- |
| [条件格式](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/filter-and-sort.xlsx) `conditionalFormatting/@sqref` | `B2:B3` | `A1:E4` | `2:3` → `A2:XFD3`，`B:B` → `B1:B1048576`，`$B$2:$B$3` → `B2:B3` |
| [方案](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/scenarios.xlsx) `scenarios/@sqref`，对照中补入属性 | `A2:A3` | `A1:A3` | `2:3` → `A2:XFD3`，`A:A` → `A1:A1048576`，`$A$2:$A$3` → `A2:A3` |
| [数据验证](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx) `dataValidation/@sqref` | `A2:A4` | `A1:C1` | `A2:A4 C:C 7:8` → `A2:A4 C1:C1048576 A7:XFD8`，`$A$2:$A$4` → `A2:A4` |
| [保护区域与忽略错误](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/print-breaks-and-ranges.xlsx) `protectedRange/@sqref`、`ignoredError/@sqref` 分别替换 | `A1:B4`、`A2` | `A1:A4` | 两处均与数据验证一行的两组输入输出相同 |
| [合并计算](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/data-consolidate-names.xlsx) `dataRef/@ref` | `A2:A3` | `A1:F4` | `2:3` → `A2:XFD3`，`A:A` → `A1:A1048576`，`$A$2:$A$3` → `A2:A3` |
| [表内超链接](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/views-and-page-setup.xlsx) 在 `pageMargins` 前插入 `<hyperlinks><hyperlink ref="B2" location="A1"/></hyperlinks>` | `B2` | `A1:B2` | `2:2` → `A2:XFD2`，`B:B` → `B1:B1048576`，`$B$2` → `B2` |
| [合并区域](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/merged-cells.xlsx) `mergeCell/@ref` | `A1:C1` | `A1:E5` | `1:1` → `A1:XFD1`，`$A$1:$C$1` → `A1:C1` |

条件格式另测两份副本。输入 `B2:B3 G:G 5:6 $K$8` 时重存为 `G1:G1048576 B2:B3 A5:XFD6 K8`，整列移至首项。输入 `B2:B3 ???` 时整个条件格式元素消失。两例已用区域均为 `A1:E4`。

## 未实测范围

本轮环境为 macOS 桌面版，仅对上述 Transitional XML 做单属性替换。Windows、网页版、Strict、x14 扩展简写、整列及跨多行合并、列表越界与倒序、其他列表同时混用简写和绝对标记的行为均未实测。此次未操作编辑权限、错误提示、超链接跳转、合并计算或条件格式着色界面。
