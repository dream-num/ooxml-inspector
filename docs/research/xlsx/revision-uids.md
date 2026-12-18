# 工作表、表格、表列和自动筛选的标识

复制含表格的工作表后，Excel for Mac 为新工作表、表格和表列写入不同的标识，表格内的自动筛选仍沿用原标识。同一张表格和它的自动筛选可以有不同的 `xr:uid`。

## 规范

- [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §18.3.1.99、§18.5.1.2、§18.5.1.3、§18.3.1.2 分别定义 `worksheet`、`table`、`tableColumn` 和 `autoFilter`。Strict 与 Transitional 的 `sml.xsd` 均未在这四种类型中声明 `uid`。
- [MS-XLSX §2.5.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/05198417-f8f7-4ee4-9678-59599f962c90) 定义了 `xr:uid`。[§5.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5ba37a83-255b-4e2d-ae7b-b4d14d44ad3a) 的 `http://schemas.microsoft.com/office/spreadsheetml/2014/revision`（`xr`）和 [§5.17](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1c6fdaed-8a40-4086-be07-0135b10b8f90) 的 `http://schemas.microsoft.com/office/spreadsheetml/2016/revision3`（`xr3`）各声明了一个 `uid` 属性，类型均为 `ST_Guid`。上述条款未规定这四个位置的复制规则，也未要求表格与筛选的标识相等。
- ECMA-376 Part 1 §22.9.2.4 和两版 `shared-commonSimpleTypes.xsd` 将 `ST_Guid` 限制为带花括号、按 8-4-4-4-12 分组的十六进制数，字母须大写。基类型为 `xsd:token`，首尾 XML 空白折叠后不参与匹配。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 分别操作[带两列表格的母本](../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)的独立副本。直接保存、将工作表名改为 `Orders`、将表名改为 `OrdersTable`、将 B1 列名改为 `Amount` 四次实验中，工作表、表格、自动筛选和两列的五个标识均与母本一致。

在另两份副本中分别复制第一张工作表到同一工作簿。两次均读到新表名 `Sheet1 (2)` 和表格名 `表1_3`。下表列出[其中一份复制件](../../../packages/xlsx/tests/fixtures/excel-native/tables/copied-sheet-uids.xlsx)各标识的首组。两次实验中标识的变化情况一致。

| 位置 | 属性 | 原工作表 | 复制出的工作表 |
| --- | --- | --- | --- |
| `worksheet` | `xr:uid` | `00000000` | `EF99A83A` |
| `table` | `xr:uid` | `B877A7A6` | `A60F9531` |
| `table/autoFilter` | `xr:uid` | `B877A7A6` | `B877A7A6` |
| `tableColumn`（Item） | `xr3:uid` | `22E37A7B` | `D1CEC1AD` |
| `tableColumn`（Score） | `xr3:uid` | `7B2C2C51` | `8FD6C630` |

[普通区域筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/links-filters-validation.xlsx)的 `Main` 工作表上，`worksheet/autoFilter` 也写有 `xr:uid`。

### 边界输入读取与重存

重开脱敏后的复制件，两张工作表的名称、表格名称和 B1 列名均与保存前一致。直接重存后，两个工作表 XML 与两个表格 XML 均逐字节不变，复制件中表格与自动筛选的标识仍然不同。

## 未实测范围

未实测 Windows、Web、Strict 原生写出、跨工作簿复制、单独复制表列和非法标识的 Excel 重存行为。
