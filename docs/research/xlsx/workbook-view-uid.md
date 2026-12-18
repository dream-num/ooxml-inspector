# 工作簿视图的标识（`xr2:uid`）

Excel for Mac 在同一工作簿中新建窗口时，为新增的 `workbookView` 写入不同的 GUID。工作表的 `sheetView/@workbookViewId` 仍是从零开始的整数索引。仅切换工作表标签的显示状态时，样张中原视图的 GUID 保持不变。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.2.1、§18.2.30 和 §18.3.1.87 分别定义 `bookViews`、`workbookView` 与工作表的 `sheetView`。Strict 和 Transitional 的 `sml.xsd` 中，`bookViews` 可省略，声明时至少包含一个 `workbookView`。`CT_BookView` 未声明 `uid`。工作表视图的 `workbookViewId` 必填，类型为 `xsd:unsignedInt`，按位置指向工作簿视图。

[MS-XLSX §2.5.7](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c2faaffb-57cb-444f-9959-71fee7bb8a10) 和 [§5.16](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7b729443-d0cd-434e-8d8c-b228f701a55b) 在 `http://schemas.microsoft.com/office/spreadsheetml/2015/revision2`（`xr2`）中定义了 `uid` 属性。类型为 `ST_Guid`，按 ECMA-376 Part 1 §22.9.2.4 和两套 `shared-commonSimpleTypes.xsd`，基类型为 `xsd:token`，花括号内是按 8-4-4-4-12 分组的大写十六进制数字。

§2.5.7 列出的引用者是 `CT_SparklineGroup`。上述条款没有规定 `workbookView` 上的使用方式，也未规定同一工作簿的所有视图是否都应带有这个属性。以下记录来自 XLSX 实测。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 分别打开[命名区域样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/defined-names.xlsx)的独立副本，读取窗口数量和各窗口的 `display workbook tabs`。保存后按 `xl/workbook.xml` 中的声明顺序比较视图。母本的唯一视图带有 `xr2:uid="{00000000-000D-0000-FFFF-FFFF00000000}"`。

| 操作 | 窗口数 | 各视图的 `showSheetTabs` | 各视图的 `xr2:uid` |
| --- | --- | --- | --- |
| 直接保存 | 1 | 省略 | 与母本相同 |
| 隐藏工作表标签 | 1 | `0` | 与母本相同 |
| 新建窗口 | 2 | 均省略 | 第一个与母本相同，第二个为 `{FCE92142-864B-7D4A-9968-F83E810C58D8}` |
| [新建窗口，仅在新窗口隐藏工作表标签](../../../packages/xlsx/tests/fixtures/excel-native/workbook/two-window-views.xlsx) | 2 | 省略、`0` | 第一个与母本相同，第二个为 `{E19696CD-B92D-2443-8A14-DB88B008FFA2}` |

最后一组中，新建后按窗口序号读取的标签显示状态依次为假、真，重新打开后为真、假。两次保存的 XML 中，隐藏标签的视图都排在第二位。工作表的两个 `sheetView` 分别声明 `workbookViewId="0"` 和 `workbookViewId="1"`。

### 边界输入读取与重存

两组双窗口文件脱敏后分别用 Excel 重开并保存，窗口数均为 2。两份文件中各自的 `workbookView` 顺序和全部属性均与重存前一致。

用 openpyxl 3.1.3 读取并另存最后一组样张，仍有两个视图，`showSheetTabs` 依次为 `1`、`0`，两个 `xr2:uid` 均消失。

## 未实测范围

Windows 版 Excel、Excel 网页版、Strict 原生写出以及 Excel 对标识缺失、重复或词法非法的输入如何重存均未实测。
