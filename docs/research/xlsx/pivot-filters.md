# 透视表高级筛选

透视表的高级筛选保存在定义根节点的 `filters`。同一份文件还有两处容易混淆的声明。报表筛选区使用 `pageFields`，手动隐藏的成员可在 `pivotFields/pivotField/items/item` 上标记 `h`。高级筛选的内层 `autoFilter` 还可能嵌套一个同名的 `filters`，用于列出允许的值。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.33、§18.10.1.34、§18.18.59、§18.3.1.2 和附录 A.2。逐项对照 Strict 和 Transitional 的 CT_PivotFilters、CT_PivotFilter 与 ST_PivotFilterType，两套 Schema 对这些声明的约束一致。

- 筛选集合可含零个或多个 filter，count 为可选无符号整数，默认 0。单条规则依次含一个 autoFilter 和可选 extLst。嵌入的 autoFilter 结构与工作表自动筛选相同。
- fld 和 id 是必填无符号整数，分别表示字段位置和透视表分配的唯一标识。必填的 type 有 66 个枚举值，含 unknown、排名、标签、值和日期相关条件。
- 可选的 mpFld、iMeasureHier、iMeasureFld 分别引用成员属性字段、度量层次结构和度量字段。evalOrder 为有符号整数，默认 0。name、description、stringValue1、stringValue2 的类型是 ST_Xstring。
- [MS-OI29500 §2.1.760](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ac8bc22c-f207-4858-97f4-77b1be34ebfb) 说明了索引限制、iMeasureFld 默认值 0 和 evalOrder 为 −1 时次序无关的语义。下文另列省略 iMeasureFld 的实测结果。

### 整日筛选

[MS-XLSX §2.2.4.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952) 将 `{0605FD5F-26C8-4aeb-8148-2DB25E43C511}` 放在单条 `filter` 的 `extLst/ext` 上。[§2.4.46](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/432756fe-5b79-480d-8459-eb24c0a60e4a) 指定子元素 `x15:pivotFilter` 的命名空间为 `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main`。

[§2.6.95 CT_PivotFilter](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f81551bb-12f7-47e4-b10d-7162bfa177ec) 的 XSD 没有子元素，`useWholeDay` 为必填布尔属性，允许 `1`、`true`、`0`、`false`。正文另有两条限制。

- 对未列入该节表格的筛选类型，该属性必须为假。表中共 40 项，包含 `percent` 和 `sum`，未列出 `yesterday`、`yearToDate`。
- 对表内类型，如果透视表名称与时间线缓存中至少一项关联透视表的名称相同，该属性必须为真。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[单表母本](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-no-records.xlsx)的副本中，将 Sales!A2:A5 设为日期时间格式，依次写入 45002、45003、45004.5、45005。刷新后四行金额分别为 7、12、3、4，总计 26。通过 VBA 打开透视表的 `SaveData`，对第一个行字段调用 `PivotFilters.Add2`，类型为 `xlDateBetween`，两端传入字符串 `"2023/3/18"` 和 `"2023/3/19"`。每次变更前清除该字段已有的筛选。

三次保存的 `autoFilter` 都是大于等于 45003 且小于等于 45004。结束日中午的记录值是 45004.5，金额为 3。

| VBA 参数 `WholeDayFilter` | Excel 写出的扩展 | 重新打开并刷新后的结果 |
| --- | --- | --- |
| [True](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-filters-whole-day.xlsx) | `x15:pivotFilter useWholeDay="1"` | 含 3 月 19 日中午的记录，B12 为 15 |
| False | 无 | 仅 3 月 18 日，B11 为 12 |
| 省略 | 无 | 仅 3 月 18 日，B11 为 12 |

显式指定参数时，`PivotFilter.WholeDayFilter` 分别读回 True 和 False。三份文件各自刷新重存后，`filters` 子树均与重存前一致。原生样张仅对作者、最后修改者、绝对路径及透视缓存刷新者做了脱敏。

### 边界输入读取与重存

[构造脚本](probe-pivot-filters.py) 使用 Python 标准库，以[列字段样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-column.xlsx)和[日期样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-cache-dates.xlsx)为母本，先核对文件摘要，再将筛选写到 pivotTableStyleInfo 之后。输出目录须为新目录。

```sh
python3 docs/research/xlsx/probe-pivot-filters.py inputs
python3 docs/research/xlsx/probe-pivot-filters.py results --case pair --excel
```

第一条命令只构造文件。第二条在 Mac Excel 中用独立副本验证双条件案例。去掉 `--case pair` 可串行验证全部案例。脚本沿用 [Excel 重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh) 的路径检查，在保存前分别读取刷新前后 Sales!A9:D14，再输出两份文件的筛选 XML。比较前应确认刷新返回成功，初次打开显示的缓存值可能尚未更新。

列字段样张按地区与产品求 Amount 平均值。原始总平均为 6.5，East 为 5，North 为 4，West 为 12。下表记录合成输入经 Excel 刷新并重存的结果。

| 输入 | 刷新后的读数和写出行为 |
| --- | --- |
| caption | Region 以 E 开头，仅 East，总平均 5。stringValue1 为 E，内层条件为 E*，重存省略 operator="equal" |
| [between](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/pivot-filters-between.xlsx) | 标签 E 至 P，保留 East 和 North，总平均 14/3。外层有两个字符串，内层 customFilters 用 and="1" 连接两项比较 |
| value | 平均值大于 5，仅 West，总平均 12。iMeasureFld="0" 指向第一个值字段 |
| [pair](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/pivot-filters-pair.xlsx) | Region 的值筛选加上 Product 等于 Coffee。仅 West 和 Coffee，C12 为 12。第二条的 customFilter 被改写为 filters/filter，保留 stringValue1 |
| [rank](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/pivot-filters-rank.xlsx) 和 bottom | 前两项为 East 与 West，总平均 22/3。末一项为 North，平均 4。两者 type 均为 count，后者 top="0"。Excel 在 top10 上分别补入 filterVal="2" 和 "1" |
| order | 指定 id="12"、evalOrder="-1"、名称及描述，四项均保留 |
| no-field | 仅从 value 中去掉 iMeasureFld，刷新后总平均仍为 6.5，重存后没有 filters。该样张的结果与显式零有差异 |
| date 和 date-month | 日期母本按天求和。45003 至 45004 包含 3 月 18 日与 19 日，合计 15。M3 配合 dynamicFilter 选中 3 月全部四行，合计 26 |
| date-whole 和 date-off | 保持结束日记录在零点，分别声明 `useWholeDay="1"` 和 `"0"`，均合计 15。重存后前者保留扩展，后者省略扩展 |
| date-time 和 date-time-whole | 将结束日的 A4 改为 45004.5，不变更比较条件。无扩展时合计 12，声明 `useWholeDay="1"` 时合计 15 |

用 openpyxl 3.1.3 另存原生整日样张及 date-time-whole 的 Excel 输出，两份文件均丢失整日扩展，内层比较值保持不变。在后一份另存件上，Excel 打开时显示缓存总计 15，刷新后为 12。在独立副本中只补回该扩展，刷新后恢复为 15。

对照操作中，AppleScript 隐藏 West 后仅见 `item h="1" x="1"`，总平均 14/3。在 between 样张调用 `clear label filters` 后恢复到 6.5，重存移除 filters。AppleScript 的 `count of pivot filters` 在筛选已生效时仍为 0。使用 `make new pivot filter` 返回 −50，`auto show` 在本次调用中未改变读数与文件。以上样张由脚本构造输入、Excel 实际刷新和保存，未通过这两个接口创建规则。

三份已归档样张脱敏后重开、刷新、保存，筛选子树保持一致。用 openpyxl 3.1.3 分别另存 caption、pair、rank 的 Excel 输出，筛选列上新增 hiddenButton 和 showButton 显式值，Excel 再刷新时三个总平均与各自对照相同。

### 省略度量字段时规范默认值与实测的差异

[MS-OI29500 §2.1.760](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ac8bc22c-f207-4858-97f4-77b1be34ebfb) 给出默认值 0，但 value 和 no-field 两个输入的刷新结果不同。这组读数仅覆盖当前样张的值筛选。

## 未实测范围

未实测 Windows、Web、Excel 原生 Strict 写出、OLAP 成员属性与度量层次结构、关联时间线缓存时的整日约束、损坏文件的修复行为。枚举清单来自规范，未逐一验证全部枚举的界面行为。
