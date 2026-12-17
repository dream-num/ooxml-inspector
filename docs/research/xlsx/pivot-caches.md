# 工作簿的透视缓存引用与 Excel 重存

在下述样张中，三张透视表使用两份缓存。Excel 重存时会重新分配缓存标识。检查共享关系时，需要在各文件内沿关系找到缓存定义，再比较使用该定义的透视表和数据源。

## 规范

下列章节编号来自 ECMA-376 第四版 Part 1。Part 1 的 Strict 与 Part 4 的 Transitional 两份 `sml.xsd` 对这组元素的基数及属性类型要求一致。两套命名空间见[工作簿](workbook.md)。

- §18.2.27、§18.2.18 及附录 A.2 的 `CT_Workbook`、`CT_PivotCaches` 允许工作簿省略 `pivotCaches`。该容器至多出现一次，存在时至少要有一个 `pivotCache`。容器没有 `count` 属性。
- §18.2.17、§22.8.2.1 及 `CT_PivotCache` 要求每项有 `cacheId` 和 `r:id`。前者为工作簿内唯一的 `xsd:unsignedInt`，允许 0。后者是 `ST_RelationshipId` 字符串，指向工作簿与缓存定义之间的显式关系。两项均无默认值。
- §12.3.11 至 §12.3.13 区分透视表、缓存定义与缓存记录。工作表通过 `pivotTable` 关系指向透视表，透视表通过 `pivotCacheDefinition` 关系指向定义。工作簿的 `r:id` 也指向定义。缓存记录通过定义自己的关系查找。关系 ID 只在各自来源 Part 下解释。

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

在已安装 Excel 的 macOS 上，从仓库根目录运行以下命令。重存脚本只改动临时副本。[比对脚本](probe-pivot-caches.py) 针对本组 Transitional 样张，按关系目标核对工作簿和透视表，再按共享缓存的表名集合比对来源和记录数。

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

## 未实测范围

未逐次观察修复提示。未实测 Windows、Web、Strict 原生写出、无效 ID 修复、外部数据源或大缓存性能。
