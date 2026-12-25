# 切片器缓存与交叉筛选

透视表切片器的成员可以同时标为选中和无数据。普通缓存关闭交叉筛选后，Excel 仍能保留显式的无数据标记 `nd="1"`。普通表格样张省略了 `data`，以扩展声明表格和列的标识。工作簿如何指向缓存文件见[切片器引用](slicer-references.md)。

## 规范

[MS-XLSX §2.6.70 缓存定义](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/808f571c-eac4-4091-9b4f-c8882d43de49) 的 name 和 sourceName 必填。pivotTables、data、extLst 均可省略。出现 data 时，[§5.4 x14 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165)要求 tabular 和 olap 二选一。若有 pivotTables，至少包含一个带 tabId 和 name 的 pivotTable。若 tabular 中声明 items，至少包含一个 i，count 可省略。

[§2.6.83 普通透视表切片器缓存](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3ffb16d6-f376-403c-8282-bff4dc78eef8) 的 pivotCacheId 必填，sortOrder 默认 ascending，customListSort 和 showMissing 默认真，crossFilter 默认 showItemsWithDataAtTop。[§2.6.85 成员](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/369b3e9c-afa7-4792-ac78-c6f0ed44fd6f) 的 x 指向缓存字段内的项，s 表示选中，nd 表示无数据。两者默认假。正文要求 crossFilter 为 none 时不能写 nd，XSD 将 nd 声明为可选的 `xsd:boolean`，未限定该组合。

[缓存扩展表](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/69dc815f-c5f1-4eef-9276-19b5a8d7f28a) 给出附加透视表、表格来源与隐藏无数据项三个扩展。按 [§2.6.97 CT_TableSlicerCache](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c3629be2-99fe-44b7-970c-3ea6df625cf5)，tableId 和 column 分别对应 table 和 tableColumn 的 id。

### OLAP 缓存和选中项

[OLAP 数据 §2.6.80](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9b19292c-baf8-419f-83b5-1a04ae068174) 和 x14 Schema 要求 `pivotCacheId` 为无符号整数。子元素依次是必填的 `levels`、`selections` 与可选的 `extLst`。[层级列表 §2.6.79](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/92a134a9-9d45-4596-b516-7ff321c5bd08)和[选中项列表 §2.6.81](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/79b764ff-71fc-415f-9243-6e99d1957a8e)各有至少一个直接条目和可选的无符号 `count`。

- [层级 §2.6.78](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e3ebe2f5-23c4-45cb-9e30-10b78347fee1)必填 `uniqueName` 和 `count`。正文将计数解释为数据源中该层级的成员总数，并列出零为默认值，XSD 仍要求显式声明。标题 `sourceCaption` 可省略。正文限制唯一名为 1–32767 字符，标题至多 65535 字符，XSD 仅限 `ST_Xstring`。
- [排序 §2.7.19](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c51d0e2d-4edd-4fcc-9858-f18823e92cfd)允许 `natural`、`ascending`、`descending`，默认自然顺序。[交叉筛选 §2.7.21](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d8f640b3-a6ec-453a-acfc-f93a6656d0fd)允许 `none`、`showItemsWithDataAtTop` 和 `showItemsWithNoData`，默认有数据项置顶。
- [范围列表 §2.6.77](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c8858f0b-6590-4876-9929-3908061a915b)可省略或为空。每个[范围 §2.6.76](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e6d2f81b-73e1-49dd-b405-68891772578e)必填无符号起始索引 `startItem`，至少一个 `i`。正文要求起点为零或 1000 的倍数，范围内最多 1000 项。XSD 不要求整千起点，也没有条数上限。
- [成员 §2.6.74](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4fc8bc09-769e-47fd-b4d9-936f23b7f24d)和[选中项 §2.6.82](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/85311195-3a77-47ae-9a02-10e7495e817a)必填唯一名 `n`，允许零到多个[祖先 §2.6.75](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/28532f12-970e-41da-83f6-cb2461a80b85)，从直接父项开始，各自必填 `n`。成员还可声明标题 `c` 和无数据标志 `nd`，后者默认假。正文要求所在层级的 `crossFilter` 为 `none` 时不得写出 `nd`，XSD 允许独立声明该布尔属性。

### x15 扩展

[§5.3 x15 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e42bbfd7-2a3d-4308-a4f3-30313fc506b9) 中有两种与透视表关联的扩展，两者都使用 SpreadsheetML 的 `ext` 宿主。

- `{03082B11-2C62-411C-B77F-237D8FCFBE4C}` 对应[附加透视表 §2.4.60](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e6c858b3-5d44-4f46-9931-7e0d93d59755)。x15 容器复用[x14 列表类型 §2.6.72](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/02a103ce-599e-4bd3-9660-540143e686c5)，至少一个 x14 的 `pivotTable`，禁止重复。[透视表引用 §2.6.73](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/24e77636-2133-42cc-9e74-60497618a5d5)要求 `name` 与无符号的 `tabId`，对非工作表透视表忽略 `tabId`。
- `{470722E0-AACD-4C17-9CDC-17EF765DBC7E}` 对应[隐藏无数据项 §2.4.53](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c2b82e4b-8d66-41a2-98a5-a66e60d719a4)。[外层计数 §2.6.103](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4c8e1834-9954-4020-9dd4-066d9ea42d0d)表示列出的层级数，可省略，默认零。允许零到多个[层级 §2.6.104](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1aec1629-336f-4ac1-963b-c76669784925)，每项必填唯一名与隐藏项数。两个计数都是无符号整数。正文同样限定唯一名为 1–32767 字符，XSD 仅限字符串类型。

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

## Excel for Mac 16.118.1（16.118.26121929，简体中文）实测

### 关闭交叉筛选时的无数据标记

在[原生透视表切片器样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-pivot.xlsx)的 `xl/slicerCaches/slicerCache1.xml` 中，仅给 Region 缓存的 `tabular` 加上 `crossFilter="none"` 作为对照。分别复制该对照文件，每份只修改第一个成员（`x="0"`）的 `nd`。每份均无修复提示，打开后读取 Sales!A9:D14，总平均值均为 6.5。重存后仍为 `crossFilter="none"`，三个成员的顺序仍为 0、2、1。

| 输入的 nd | 重存后的 nd |
| --- | --- |
| 省略 | 省略 |
| `0` | 省略 |
| `1` | `1` |
| `2`（超出布尔词法） | 省略 |

`2` 是单独的词法探测，重存省略不能证明 Excel 将其解释为假。以上结果仅适用于普通透视表缓存。仓内没有带 OLAP 数据源的脱敏母本，OLAP 层级中的同名属性组合未实测。

## 公开文件核对

解压公开仓库 Shobhith01 的 `sales-performance-dashboard-excel` 在版本 `78d375b28b1f6aa744afcb6effa72d3012e01e9f` 的 `Sales Performance Dashboard.xlsx`。第一份切片器缓存的年份层级从零开始写出 2018 至 2021 四项，选中项为该层次的全部成员引用。隐藏无数据项扩展的外层 `count="1"`，唯一一个年份层级的 `count="0"`。文件生成平台与版本未知。

## 未实测范围

以上筛选操作通过透视项完成。核对 OLAP 样张时桌面锁屏，无法操作 Excel，未实测 OLAP 连接、附加透视表和隐藏无数据项扩展的原生写出或重存。附加透视表仅用构造件验证读取与报错。未实测点击切片器按钮后的交互、Windows、Web、原生 Strict 或其他非法声明的修复行为。
