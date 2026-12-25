# 透视缓存的元组、查询与计算成员

同一个透视缓存定义可以既有 `tupleCache` 布尔属性，又有同名的子元素。公开样张的子元素中有 40 条值和 391 条查询。另一份样张同时声明计算度量和命名集。

## 规范

### 缓存结构

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.67、§18.10.1.94 及两版 `sml.xsd` 的 `CT_PivotCacheDefinition`、`CT_TupleCache` 将属性与子元素分开。属性默认假。子元素可省略，出现在 KPI 与计算项之间。以下子元素按顺序各至多一次，末尾可有 `extLst`。

| 子元素 | 声明与基数 | Part 1 条款 |
| --- | --- | --- |
| `entries` | 至少一项，允许 `m/n/e/s`。格式与[元组、成员属性](./pivot-cache-records.md)使用共享项的类型 | §18.10.1.28 |
| `sets` | 至少一个 `set`，必填有符号整数 `maxRank` 和 `setDefinition`。零到多组 `tpls` 后可有一组 `sortByTuple`。排序默认 `none`，查询失败标志默认假 | §18.10.1.88–89、91 |
| `queryCache` | 至少一个 `query`，每项必填 `mdx`，可有一组 `tpls` | §18.10.1.75–76 |
| `serverFormats` | 允许空列表。`serverFormat` 的 `culture`、`format` 均可省略 | §18.10.1.86–87 |

Part 1 §18.18.74 和两版 `ST_SortType` 将集合的 `sortType` 限定为 `none`、`ascending`、`descending`、`ascendingAlpha`、`descendingAlpha`、`ascendingNatural` 和 `descendingNatural`。条目中的数值按 `CT_Number` 的 `xsd:double` 声明，含 `INF`、`-INF` 和 `NaN`。

各容器均允许可选的无符号 `count`。§18.10.1.92–93 的元组容器可声明 `c`，至少一个 `tpl`，必填无符号的 `item`。`fld` 与 `hier` 在 XSD 中均为可选属性。

### Office 条注和计算成员

- [MS-OI29500 §2.1.799](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/9af15714-a00f-4a52-90aa-e4fe8a4be470) 要求字段和层次索引互斥。层次索引下的 `item` 可用 4294967294 和 4294967295 表示全部成员、默认成员。[§2.1.795](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/19b9ace7-dba0-48ac-9112-554150c1563a) 要求区域与格式互斥，另列出区域清单、31 字符的区域上限和 65535 字符的格式上限。
- [§2.1.796](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/35903725-44d7-4cb0-8faf-96d3d3dc0463) 把集合自身的计数解释为结果规模，未知时使用 4294967295。其余计数小于 2147483648，最大排名为 0 至 1048576，集合定义最多 65535 字符。[§2.1.789](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/17df2d7d-d5bd-4329-906b-1d4b4adc0c02) 限制查询 MDX 少于 65535 字符。上述范围比 XSD 窄。
- Part 1 §18.10.1.10–11 的 `calculatedMembers` 位于计算项之后、维度之前，至少一个 `calculatedMember`。每项必填 `name`、`mdx`，可带扩展列表。`solveOrder` 为有符号整数，默认零。`set` 默认假。[§2.1.745](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/6e081fec-e424-41c1-be2e-8f97ec01cf18) 要求普通成员写出成员名和层次，命名集则禁止这两项和父项。XSD 对这三个字段分别标为可选，未限定名称长度或按创建版本限定 MDX 长度。

### 微软扩展

[MS-XLSX §2.2.4.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e5333e58-90f1-4f3e-8a80-399ea0a07f78) 通过两个 URI 分别扩展计算成员。两个扩展的元素名相同，所属命名空间不同。

- `{0C70D0D5-359C-4A49-802D-23BBF952B5CE}` 对应 [x14 §2.4.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bc43a89b-8aac-4a07-a9fe-8aeabd85d547)、[§2.6.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2548a3c3-7ea9-4129-a460-dbe2ce72d045) 和 [§5.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165)。普通成员不得声明显示文件夹、层次展平、动态集合及排序去重开关。正文规定长 MDX 为空或长度在 32767 与 1073741823 之间，不含端点。超过 32767 时宿主的 `mdx` 须为一个空格。XSD 只限定字符串类型。
- 可选的 [x14 元组表 §2.6.16](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/98e4e00b-f1ab-4481-af5a-03e5d7e73b18) 依次要求列头和行。§2.6.17–21 要求列头数和每行条目数等于列数，行数等于行声明。行列数默认均为 1。正文要求乘积不超过 3000，XSD 对维度只要求无符号整数。列头的层级与层次名称、行内唯一名与显示名均为可选字符串。
- `{57DEB092-E4DC-418E-9C9A-C0C97F8552CB}` 对应 [x15 §2.4.44](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9370df00-d6e3-4242-911f-ce734680bc90)、[§2.6.93](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/fe7c6847-6204-4120-b6d9-5efe6deb8bde) 和 [§5.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e42bbfd7-2a3d-4308-a4f3-30313fc506b9)。度量组、编号格式和度量标志均可省略。度量标志默认假，[§2.7.25](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/34112e90-3dc9-4f8e-80aa-79a77fbec709) 将格式限定为 `default`、`number` 或 `percent`，默认 `default`。

两版 XSD 的 `CT_ServerFormat` 允许 `culture` 和 `format` 分别出现，未规定二者互斥。

## 公开文件核对

解压 Open XML SDK 版本 `431ab05cf160248cc3885a4a766026d4f8243792` 中的两个 Transitional 测试文件（测试资产集 `v2FxTestFiles` 的 `spreadsheet` 组），检查各自第一份透视缓存定义。

- `Pivot3.xlsx` 写出 `tupleCache="1"` 和同名子元素。40 条缓存值的第一项为数值 1642327.6862000017，元组含两个字段引用。391 条查询中 41 条有元组，包含层次 104 与成员 4294967295 的组合。唯一一项服务器格式只写 `culture="en-US"`。
- `Pivot4.xlsx` 有两个计算成员。度量的 `mdx` 为 `1`，有成员名与层次，省略 `set`。命名集写出 `set="1"` 和 `solveOrder="2"`，省略成员名、层次和父项。

## 未实测范围

离线副本可在同一 `serverFormat` 中给出 `culture="zh-CN" format="0"`，或在同一 `tpl` 中给出 `fld="1" hier="2" item="0"`。计算成员可单独省略 `memberName`、给普通成员增加 x14 的 `dynamicSet`，或保持基础 `mdx` 不变而增加超过 32767 字符的 `mdxLong`。元组表可只改 `rowCount` 或 `columnCount`，保持原有列头和行内容。这些组合在桌面 Excel 中的打开提示与重存结果未实测。缺少可脱离外部连接复现相应 OLAP 声明的脱敏母本，未访问数据源。

文件生成平台和版本未知，未执行查询。桌面锁屏，未实测 Excel 写出、重存、Strict、集合排序、两类计算成员扩展、长度与非法组合边界。公开文件中未见 `sets` 和上述 x14、x15 扩展。
