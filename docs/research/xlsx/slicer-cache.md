# 切片器缓存与交叉筛选

透视表切片器的成员可以同时标为选中和无数据。普通表格样张省略了 `data`，以扩展声明表格和列的标识。工作簿如何指向缓存文件见[切片器引用](slicer-references.md)。

## 规范

[MS-XLSX §2.6.70 缓存定义](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/808f571c-eac4-4091-9b4f-c8882d43de49) 的 name 和 sourceName 必填。pivotTables、data、extLst 均可省略。出现 data 时，[§5.4 x14 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165)要求 tabular 和 olap 二选一。若有 pivotTables，至少包含一个带 tabId 和 name 的 pivotTable。若 tabular 中声明 items，至少包含一个 i，count 可省略。

[§2.6.83 普通透视表切片器缓存](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3ffb16d6-f376-403c-8282-bff4dc78eef8) 的 pivotCacheId 必填，sortOrder 默认 ascending，customListSort 和 showMissing 默认真，crossFilter 默认 showItemsWithDataAtTop。[§2.6.85 成员](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/369b3e9c-afa7-4792-ac78-c6f0ed44fd6f) 的 x 指向缓存字段内的项，s 表示选中，nd 表示无数据。两者默认假，crossFilter 为 none 时不能写 nd。

[缓存扩展表](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/69dc815f-c5f1-4eef-9276-19b5a8d7f28a) 给出附加透视表、表格来源与隐藏无数据项三个扩展。按 [§2.6.97 CT_TableSlicerCache](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c3629be2-99fe-44b7-970c-3ea6df625cf5)，tableId 和 column 分别对应 table 和 tableColumn 的 id。

## Excel for Mac 16.115.3（16.115.26112915，中文）实测

### 原生写出

在[透视表切片器样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-pivot.xlsx)的独立副本中，用 AppleScript 读取 Sales!A9:D14，隐藏一个透视项，核对读数后保存，再检查 xl/slicerCaches 下两份 XML。以下片段在 Excel 的 tell 块内执行，targetBook 指已按完整路径核实的副本。

```applescript
set sh to worksheet "Sales" of targetBook
set pt to pivot table 1 of sh
set pi1 to pivot item "Coffee" of pivot field "Product" of pt
log (get value of range "A9:D14" of sh)
log (get visible of pi1)
set visible of pi1 to false
log (get visible of pi1)
log (get value of range "A9:D14" of sh)
```

| 操作 | 总平均值 | 输出事实 |
| --- | --- | --- |
| 原始 | 6.5 | Region 各项按 x=0、2、1 排列，均 s="1" |
| 隐藏 Coffee | 5 | Product 的 x=1 省略 s，x=0 仍有 s="1"。Region 的 North 和 West 仍有 s="1"，另有 nd="1" |
| 重开，再恢复 Coffee | 5 → 6.5 | 重开只有 Tea，恢复后两种产品均可见 |
| 从原始样张隐藏 Tea | 8 | Region 顺序改为 2、1、0，East 带 nd="1" |

### 边界输入读取与重存

以仅 Tea 的副本为起点，修改 Region 的 sortOrder、customListSort、showMissing 和 crossFilter。[重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/slicers-sort.xlsx) 分别保留 descending、0、0 和 showItemsWithNoData。工作簿 cacheId 在原生、[视图变体](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/slicers-display.xlsx)与排序变体中为 2、9、10，x14:pivotCacheDefinition 和 tabular 的 pivotCacheId 始终为 1020427277。

[普通表格样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-table.xlsx)的缓存没有 data，x14:extLst 下的 SpreadsheetML 主命名空间 ext 包含 x15:tableSlicerCache，tableId="1"、column="2"。四份样张脱敏后各自重开重存，视图与缓存 XML 均逐字节一致。

### 第三方重存

用 openpyxl 3.1.3 分别读取并另存仅 Tea 的透视表样张和普通表格样张，两份输出均缺少切片器视图、缓存和绘图。Excel 再打开两份输出，工作表形状数均为 0。透视表仍仅显示 Tea，总平均值为 5，另一份仍有一张普通表格。

## 未实测范围

以上筛选操作通过透视项完成。未实测点击切片器按钮后的交互、OLAP 连接、附加透视表和隐藏无数据项扩展的原生写出，以及 Windows、Web、原生 Strict 或非法声明的修复行为。
