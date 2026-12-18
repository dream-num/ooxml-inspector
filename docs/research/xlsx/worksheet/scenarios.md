# 工作表的模拟分析方案

每个 `<inputCells>` 元素保存一个可变单元格。输入值 `val` 是必填文本，Mac Excel 原生样张中既有带前导零的 `0012`，也能写出空字符串。方案集合的 `sqref` 指向生成摘要时使用的结果区域。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.99 和附录 A.2 的 `CT_Worksheet` 将可选的 `scenarios` 放在 `protectedRanges` 之后、`autoFilter` 之前，最多出现一次。Strict 与 Transitional 的 SpreadsheetML 命名空间分别为 `http://purl.oclc.org/ooxml/spreadsheetml/main` 和 `http://schemas.openxmlformats.org/spreadsheetml/2006/main`。两套 XSD 对以下元素的约束一致。

| 元素 | 子元素 | 属性 |
| --- | --- | --- |
| `scenarios`（§18.3.1.76） | 至少一个 `scenario` | 可选的 `current` 和 `show` 分别是当前选中和上次显示的方案索引，从零开始。可选的 `sqref` 为 `ST_Sqref`，XSD 定义为 `ST_Ref` 列表，未设最小项数 |
| `scenario`（§18.3.1.75） | 至少一个 `inputCells` | 必填 `name`。可选 `count` 表示可变单元格数，`user` 与 `comment` 记录最后修改人和批注。可选的 `locked` 与 `hidden` 默认均为假，效果取决于工作表保护和编辑方案权限 |
| `inputCells`（§18.3.1.52） | 无 | 必填单格引用 `r` 和输入文本 `val`。可选的 `deleted` 与 `undone` 分别记录删除与撤销删除，默认均为假。可选的 `numFmtId` 记录数字格式编号，XSD 未给默认值 |

`current`、`show`、`count` 和 `numFmtId` 均为无符号 32 位整数。`name`、`user`、`comment` 与 `val` 使用 §22.9.2.19 的 `ST_Xstring` 编码。

[MS-OI29500 §2.1.646](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/44a549a0-150b-49d0-bb6b-e02bc5122381) 记载 Office 在工作表内要求方案名称唯一。这与第四版正文一致，条注转述的标准则要求全工作簿唯一。Excel 限定 `count` 为 1 至 32，每个方案至多 32 个可变单元格。解码后名称和批注最多 255 个字符，用户名为 1 至 54 个字符。[§2.1.647](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/340d24ae-f870-4911-8038-0cb886c4aa1c) 要求两个索引都小于方案数。

[MS-OI29500 §2.1.629](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2682468c-c87f-48c5-a82b-b5f915749eb0) 记载 Excel 限制解码后的 `val` 最多 255 个字符，省略 `numFmtId` 时使用 0。第四版正文要求运行方案时排除标记为删除的输入，该条注则记载 Office 仍会使用它们。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在 [defined-names.xlsx](../../../../packages/xlsx/tests/fixtures/excel-native/workbook/defined-names.xlsx) 的副本中，将 Data!A2 设为百分比格式 `0.00%` 并写入 0.25，将 A3 设为文本格式并写入 `0012`。通过 AppleScript 为 A2:A3 创建 Trial 和 Higher，用 `change scenario` 将 Higher 的两个值改为 0.6 和文本 `0099`，解除其锁定并隐藏。两个方案的批注分别设为 Plan A 和 Plan B。

[原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/scenarios.xlsx)的 `xl/worksheets/sheet1.xml` 写出 `current="1"`，省略 `show` 和 `sqref`。两个方案均写出 `count="2"`，方案用户名已替换为 `fixture`。

| 方案 | AppleScript 读取的 locked / hidden | XML 中的保护标记 | A2 的 val / numFmtId | A3 的 val |
| --- | --- | --- | --- | --- |
| Trial | 真 / 假 | `locked="1"`，省略 hidden | `0.25` / `10` | `0012` |
| Higher | 假 / 真 | 省略 locked，`hidden="1"` | `0.6` / 省略 | `0099` |

### 边界输入读取与重存

重新打开原生样张，`get values` 读回的两组输入与表中一致，保护标志不变。重存并按相同规则脱敏后，`scenarios` 子树一致。另在母本副本中清空 A2，再为 A2:A3 创建一个方案。重开后首项读为空，首次保存与重存均写出 `<inputCells r="A2" val=""/>`。

用 openpyxl 3.1.3 读取并另存双方案样张，四个输入值保持不变。原先省略的 `locked`、`hidden`、`deleted` 和 `undone` 均显式写为 `0`。

## 未实测范围

AppleScript 创建方案摘要时返回参数错误 `-50`，未取得 `sqref` 的原生写出。未实测 Windows、Web、Strict 写出、`show`、删除与撤销删除、方案执行效果、保护权限和 Office 限值边界。
