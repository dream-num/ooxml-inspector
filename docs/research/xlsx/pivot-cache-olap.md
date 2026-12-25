# OLAP 透视缓存中的层次、指标和维度

微软零售分析工作簿的缓存定义有 88 条层次、2 个 KPI、5 个维度、5 个度量组和 9 条映射。层次本身的层级数、字段引用数和缓存字段数各有独立声明。样张中可见字段引用为 -1 的位置。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.67 及 Part 1、Part 4 的 `sml.xsd` 在缓存字段之后规定了[可选区块顺序](pivot-cache-definition.md#规范)。Strict 和 Transitional 中下列五个区块均至多出现一次，XSD 允许空列表。`count` 为可选无符号整数，文本属性均为 `ST_Xstring`。[Microsoft Support](https://support.microsoft.com/en-gb/excel/pivot-data-in-a-pivottable-or-pivotchart) 介绍了 OLAP 数据源中的度量和层次。

| 区块 | 子项及必填声明 | 条款 |
| --- | --- | --- |
| `cacheHierarchies` | `cacheHierarchy` 的 `uniqueName` 和无符号的层级数 `count` | §18.10.1.5–6 |
| `kpis` | `kpi` 的 `uniqueName` 和 `value`。标题、显示文件夹、度量组、父项、目标、状态、趋势、权重和时间成员可省略 | §18.10.1.47–48 |
| `dimensions` | `dimension` 的 `name`、`uniqueName` 和 `caption`。可选的 `measure` 默认假 | §18.10.1.24–25 |
| `measureGroups` | `measureGroup` 的 `name` 和 `caption` | §18.10.1.53–54 |
| `maps` | `map` 无必填属性。`measureGroup` 和 `dimension` 均为可选无符号整数 | §18.10.1.51–52 |

### 层次与分组

层次的 `iconSet` 为有符号整数，默认 0。`parentSet` 为无符号整数，`memberValueDatatype` 为 0 至 65535 的无符号短整数。布尔属性中 `unbalanced`、`unbalancedGroup` 无默认值，其余默认假。子元素按以下顺序各可出现一次。

1. `fieldsUsage` 可为空。每个 `fieldUsage` 必填有符号整数 `x`（§18.10.1.31–32）。
2. `groupLevels` 至少含一个 `groupLevel`，每级必填 `uniqueName`、`caption`，`user`、`customRollUp` 默认假。可选的 `groups` 在可选的级别扩展列表之前（§18.10.1.39–40）。
3. `extLst` 保存层次扩展。

§18.10.1.37、41–43 要求 `groups` 至少含一个 `group`，每组必填 `name`、`uniqueName`、`caption`，可选 `uniqueParent` 和有符号整数 `id`。每组必带一个 `groupMembers`，内含至少一个 `groupMember`。成员的 `uniqueName` 必填，`group` 默认假。以上各列表计数均可省略。

### Office 附加限制

- MS-OI29500 [§2.1.741](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ce3dcffc-9d46-4d52-a881-7969baf5c473) 和 [§2.1.742](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/f8e3fe8d-a78d-4f5b-b970-f9f5b0fa6d35) 要求层次列表出现时至少有一项，层次有标题，`measure` 和 `set` 不同时为真，`iconSet` 取 0 至 11。还限定了名称长度、维度引用及单字段层次的 `oneField` 声明。
- [§2.1.758](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e3e39bfa-42ef-489a-95f0-5a5b79682144) 和 [§2.1.759](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/cee4d9c4-c5d8-4b4b-a4f6-a26f52d0024f) 要求度量的字段列表出现时恰有一项，引用值为 -1 或有效的零基缓存字段索引。[§2.1.762](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/a7ba5505-eafb-4087-8616-d3f706eccbb1) 要求组的 `id` 为正。
- [§2.1.769](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e047f665-86f4-4768-a4b6-9bc5bda62613) 要求 KPI 有标题。该节 m 项称包含 `time` 属性的文件会被 Office 报为损坏，n 项还限制非空权重指向度量。两版 XSD 均允许写出时间成员，公开样张未声明该属性，未实测 Office 对此属性的处理。[§2.1.772](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/402db8a4-3789-41b1-a621-df9fe88402ad) 要求映射两个索引均存在且有效，从 0 开始编号。XSD 中这三个属性均可省略。

### 缓存字段与层次扩展

[MS-XLSX §2.2.4.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e5333e58-90f1-4f3e-8a80-399ea0a07f78) 在两种宿主上列出以下扩展，子元素的命名空间为 `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main`。

- 缓存字段上的 `{4F2E5C28-24EA-4EB8-9CBF-B6C8F9C3D259}` 对应 [cachedUniqueNames](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f8b77928-1226-4029-9cce-1ea2dc2fdd47)。[§2.6.126](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/a63887bd-9d52-4920-b4f2-b2be9ce48b1d) 和 [§2.6.127](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d3f652a2-7b9d-4165-bdad-abc6683b83e8) 要求至少一个 `cachedUniqueName`，`name` 和无符号索引 `index` 必填，索引在该列表内唯一。另有连接模型及索引目标限制。
- 缓存层次上的 `{B97F6D7D-B522-45F9-BDA1-12C45D357490}` 对应 [cacheHierarchy](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bbcca1a3-2cb6-484d-905a-590a9d24051b)。[§2.6.102](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d1478987-e5a6-467f-b2f1-bd7b7b48e4ed) 要求宿主 `measure` 为真，`aggregatedColumn` 为必填有符号整数，可写 -1 或所聚合的缓存层次索引。

缓存层次上的 `{8CF416AD-EC4C-4ABA-99F5-12A058AE0983}` 对应 [§2.4.16](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/17505177-25cc-4bd9-a82d-acba4ce35bac) 的同名扩展，使用 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`。

- [§2.6.22](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/eed7ca06-5e3f-4a44-8936-5e15200b29bb) 和 [§2.6.23](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/099c64ab-d32d-4cb6-87b2-2d2ae72a6b24) 规定 `setLevels` 含可选无符号 `count` 和至少一条 `setLevel`。必填的 `hierarchy` 类型为 `xsd:int`。正文列出 -2（度量层次）、-1（无层次）和指向现有层次的非负索引。
- §2.6.24 允许省略 `setLevels`，最多出现一次。`flattenHierarchies`、`measuresSet`、`hierarchizeDistinct`、`ignore` 都是可选布尔值，XSD 默认值依次为真、假、真、假。正文要求 `ignore` 为真时前三项为假。

**正文内部冲突**。[§2.6.24](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7132a6be-5003-43d5-aa6b-b1f4c9ccab32) 开头要求宿主 `set` 为真，同节 `ignore` 为真时的表格却要求宿主 `set` 为假且 `measure` 为真。下列样张未出现该写法。

两版 XSD 分别声明可选的 `measure`、`set`，没有按度量标记限制 `fieldUsage` 个数。x14 的四个布尔属性也各自可选，x15 载荷的架构没有约束宿主的 `measure`。

## 公开文件核对

解压微软公开的 `Retail Analysis Sample-no-PV.xlsx`（SHA-256 为 `82f07475d5980321a1ce20b495cbd2ac2d26fe1ec13bf02ff405d7c4f704217c`）。工作簿中 `cacheId="3"` 指向 `xl/pivotCache/pivotCacheDefinition1.xml`，五个区块的声明计数分别为 88、2、5、5、9，与实际项数相符。下列位置从 0 计数。

- 层次 7 的 `uniqueName` 为 `[Store].[Chain]`，字段引用依次为 -1 和 2。层次 83 的 `count="0"`，同时有 `oneField="1"` 和一项字段引用 0。
- 层次 46 的 `measure="1"`，扩展中 `aggregatedColumn="12"`。字段 4 的扩展列出 10 个 MDX 唯一名，首个索引为 0，名称解码后为 `[Store].[StoreNumber].&[15]`。
- 首个 KPI 的权重显式为空字符串。最后一条映射的度量组和维度索引都是 4。

对照 Excel for Mac 16.115.3（16.115.26112915）[原生三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)，两份普通缓存均未声明这五个区块。

## 未实测范围

离线边界包括在度量上加 `set="1"`、给度量增加第二项字段引用、在 `ignore="1"` 时开启 `measuresSet`，以及只删除带 x15 聚合列的宿主的度量标记。这些组合在桌面 Excel 中的打开提示与重存结果未实测。缺少可脱离外部连接复现相应 OLAP 声明的脱敏母本，未访问数据源。

公开工作簿生成环境未知，未刷新连接。本机 Excel 有其他工作簿的模态窗口，未实测 OLAP 原生写出、分组、命名集、空容器、缺失属性、引用及数值边界的重存和修复行为。Strict 原生文件和其他平台未实测。
