# 工作簿的透视缓存引用与 Excel 重存

Excel for Mac 能识别工作簿标准容器以及 x14 和 x15 扩展中的透视缓存引用。在下述单变量样张中，跨标准、x14 与 x15 任意两类容器重复声明同一 `cacheId` 均会触发修复提示，标识各异时重存会重新分配标识。检查共享关系时，需要在各文件内沿关系找到缓存定义，再比较使用该定义的透视表和数据源。

## 规范

下列章节编号来自 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1。Part 1 的 Strict 与 Part 4 的 Transitional 两份 `sml.xsd` 对这组元素的基数及属性类型要求一致。两套命名空间见[工作簿](workbook.md)。

- §18.2.27、§18.2.18 及附录 A.2 的 `CT_Workbook`、`CT_PivotCaches` 允许工作簿省略 `pivotCaches`。该容器至多出现一次，存在时至少要有一个 `pivotCache`。容器没有 `count` 属性。
- §18.2.17、§22.8.2.1 及 `CT_PivotCache` 要求每项有 `cacheId` 和 `r:id`。前者为工作簿内唯一的 `xsd:unsignedInt`，允许 0。后者是 `ST_RelationshipId` 字符串，指向工作簿与缓存定义之间的显式关系。两项均无默认值。
- §12.3.11 至 §12.3.13 区分透视表、缓存定义与缓存记录。工作表通过 `pivotTable` 关系指向透视表，透视表通过 `pivotCacheDefinition` 关系指向定义。工作簿的 `r:id` 也指向定义。缓存记录通过定义自己的关系查找。关系 ID 只在各自来源 Part 下解释。

### 工作簿扩展

[MS-XLSX §2.2.4.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e29966e2-5baa-4fcf-84c9-082025e1be13) 列出工作簿 `extLst/ext` 的 URI 与子元素。两个同名元素的 XSD 均引用 ISO/IEC 29500-4:2016 附录 A.2 的 `x:CT_PivotCaches`。扩展命名空间只用于容器，容器内的一个或多个 `pivotCache` 属于 SpreadsheetML 命名空间，属性要求同上。

| 条款与容器 | 扩展 URI | 容器命名空间 |
| --- | --- | --- |
| [§2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7d1243a8-6bc6-4f0e-833e-fedc1ffc7946) `x14:pivotCaches` | `{876F7934-8845-4945-9796-88D515C7AA90}` | `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main` |
| [§2.4.39](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/57538b20-951e-4b74-912c-68fc20177e96) `x15:pivotCaches` | `{841E416B-1EF1-43b6-AB56-02D37102CBD5}` | `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main` |

§2.4.12 描述使用 OLAP 数据源的切片器缓存所用的透视缓存。§2.4.39 要求目标缓存定义的扩展包含 `CT_PivotCacheIdVersion` 元素，且 `cacheSource/@type` 为 `external`。这两项约束涉及目标部件，容器的 XSD 无法单独表达。规范未说明 Excel 如何修复重复标识或在重存时选择容器。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生制样

用 AppleScript 在 Sales 表写入两块数据，D 列留空。

| A | B | C | E | F |
| --- | --- | --- | --- | --- |
| Region | Product | Amount | Team | Units |
| East | Tea | 7 | Red | 5 |
| West | Coffee | 12 | Blue | 4 |
| East | Tea | 3 | Red | 2 |
| North | Coffee | 4 | | |

1. 在 Excel 的“插入 → 数据透视表”中指定 A1:C5，放在 A9。勾选 Region 和 Amount，保存单表原件。B13 合计 26。
2. 重新打开副本，用 Excel 的 AppleScript 命令 `copy range` 将 A9:B13 复制到 E9，保存双表副本。两张表的缓存索引都为 1，文件内只有一份缓存定义和一份记录。
3. 在该副本中指定 E1:F4，放在 I9。勾选 Team 和 Units，J12 合计 11。保存为[三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)。缓存定义的 `refreshedBy`、核心属性中的作者及最后修改者已替换为 `fixture`，工作簿中的本机路径已移除。

三表样张中，工作簿的 `0 / rId2` 指向 `pivotCacheDefinition1.xml`，`4 / rId3` 指向 `pivotCacheDefinition2.xml`。前两张表共用第一份，第三张表用第二份。两个定义各自的 `rId1` 指向不同的记录 Part。

### 读取与重存

以脱敏后的三表样张为母本，每次用独立副本。打开后读取 Excel 的 `cache index` 与 `record count`，然后原位保存。下表中缓存 ID 按工作簿声明顺序列出，索引按“数据透视表1、2、3”的名称顺序列出。数值仅代表本轮观察。

| 对母本的改动 | 重存前 cacheId | Excel 缓存索引 | 重存后 cacheId |
| --- | --- | --- | --- |
| 无 | 0、4 | 1、1、2 | 257、258 |
| 在工作簿和所有透视表中把 0 改为 37、4 改为 9 | 37、9 | 1、1、2 | 259、260 |
| 仅交换工作簿中两条缓存声明 | 4、0 | 2、2、1 | 261、262 |
| 在工作簿与其关系文件中将 `rId2` 改为 `cacheSales` | 0、4 | 1、1、2 | 263、264 |

四轮中，从工作簿和透视表两条路径定位到的缓存定义始终一致。表 1 和表 2 共用 `Sales!A1:C5` 的 4 条记录，表 3 使用 `Sales!E1:F4` 的 3 条记录。交换声明后，按缓存索引查询得到的记录数从 4、3 变为 3、4。四份副本打开后 B13 和 J12 的合计均为 26 和 11。自定义关系名 `cacheSales` 在重存后变回 `rId2`。

### 复验

在已安装 Excel 的 macOS 上，从仓库根目录运行以下命令，用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)处理[三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)，将输出中 `scratch=` 后的临时目录传给仅依赖 Python 3 标准库的[比对脚本](probe-pivot-caches.py)。该脚本针对本组 Transitional 样张，按关系目标核对工作簿和透视表，再按共享缓存的表名集合比对来源和记录数。

```sh
log=$(mktemp)
bash .agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx > "$log" &&
    python3 docs/research/xlsx/probe-pivot-caches.py "$(sed -n 's/^scratch=//p' "$log")"
```

如需复核对象读数，在重存脚本的临时副本中，将下列代码放在 `save targetBook` 前。

```applescript
set sh to worksheet "Sales" of targetBook
repeat with j from 1 to (count of pivot tables of sh)
    set pt to pivot table j of sh
    log {get name of pt, get cache index of pt}
end repeat
repeat with j from 1 to (count of pivot caches of targetBook)
    log (get record count of pivot cache j of targetBook)
end repeat
log {get value of range "B13" of sh, get value of range "J12" of sh}
```

## Excel for Mac 16.118.1（16.118.26121929）实测

### 边界输入读取与重存

以[三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)的独立副本为输入（母本中 `pivotTable1.xml` 引用 `cacheId="4"`，`pivotTable2.xml` 与 `pivotTable3.xml` 引用 `cacheId="0"`；下表全部 6 组输入均保持三张透视表的 `cacheId` 引用无悬空，仅改动 `xl/workbook.xml` 的标准 `<pivotCaches>` 与 `extLst` 中的扩展容器，保留 `pivotCache` 的 SpreadsheetML 命名空间和原有工作簿关系）。

| 输入改动（标准 `<pivotCaches>` 与扩展容器中的 `<pivotCache>` 声明） | 打开时的表现 | 重存后的工作簿声明 |
| --- | --- | --- |
| 标准保留 `0 / rId2`；将 `4 / rId3` 移入 `x14:pivotCaches` | 无修复提示，识别两份缓存 | 两项均写入标准容器，标识为 492、493 |
| 标准保留 `0 / rId2`；将 `4 / rId3` 移入 `x15:pivotCaches` | 无修复提示，识别两份缓存 | 两项均写入标准容器，标识为 494、495 |
| 对照：标准保留 `0 / rId2`、`4 / rId3`；`x14:pivotCaches` 追加唯一标识 `5 / rId3` | 无修复提示，打开并重存正常 | — |
| 标准保留 `0 / rId2`、`4 / rId3`；`x14:pivotCaches` 追加重号 `0 / rId3` | 提示文件部分内容有问题，询问是否尝试恢复 | 未核对修复结果 |
| 标准保留 `0 / rId2`、`4 / rId3`；`x15:pivotCaches` 追加重号 `0 / rId3` | 提示文件部分内容有问题，询问是否尝试恢复 | 未核对修复结果 |
| 标准保留 `0 / rId2`；`x14:pivotCaches` 与 `x15:pivotCaches` 均声明 `4 / rId3` | 提示文件部分内容有问题，询问是否尝试恢复 | 未核对修复结果 |

前两轮重存后均保留 `pivotCacheDefinition1.xml` 与 `pivotCacheDefinition2.xml`。对照轮复用了 `rId3` 但分配了不重复的 `cacheId="5"`，可无提示打开；后三轮在保证所有透视表 `cacheId` 引用均有效的前提下，分别引入标准与 `x14`、标准与 `x15`、`x14` 与 `x15` 之间的重复 `cacheId`，三组均触发修复弹窗。**规范与 Excel 读取行为有差异**。第二份缓存来源为工作表 `Sales!E1:F4`，不符合上述 OLAP 使用场景或 x15 的外部来源要求，Excel 仍能读取。重存结果仅反映本组输入，不能据此推断外部数据源的写出方式。

## 未实测范围

- 未实测 Windows Excel、Excel 网页版、Strict 原生写出及含 x14 或 x15 透视缓存扩展的 Strict 工作簿。
- 未实测实际连接的 OLAP、数据模型及其他外部数据源，也未实测大缓存性能。
- 16.115.3 未逐次观察修复提示。16.118.1 核对了上述三类跨容器重号与唯一标识对照，但其他无效标识及空 `<x14:pivotCaches/>` 或 `<x15:pivotCaches/>` 是否触发修复仍未实测。
