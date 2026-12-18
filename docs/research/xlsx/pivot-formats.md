# 透视表格式的作用区域与索引

普通格式、条件格式和透视图格式都可以用 `pivotArea` 描述作用区域，但它们引用的对象不同。Excel for Mac 在数据字段引用中写出 `field="4294967294"`，在字段范围条件格式中还会写出没有 `x` 子元素的引用。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.73、附录 A.2 及 Part 4 的 `sml.xsd` 中，透视表定义在 `dataFields` 之后、`pivotHierarchies` 之前依次允许以下三个可选列表。每种列表出现时至少有一个条目，`count` 为可选的无符号整数，默认值为 0。

| 列表与条目 | Part 1 条款 | 区域和属性 |
| --- | --- | --- |
| `formats/format` | §18.10.1.35–36 | 一个 `pivotArea`。可选 `dxfId` 指向差量格式，`action` 默认 `formatting`，另允许 `blank`、`drill` 和 `formula` |
| `conditionalFormats/conditionalFormat` | §18.10.1.18–19、§18.10.1.66 | 必须有一个 `pivotAreas`，内含零至多个 `pivotArea`。必填 `priority`，`scope` 默认 `selection`，`type` 默认 `none` |
| `chartFormats/chartFormat` | §18.10.1.12–13 | 一个 `pivotArea`。必填无符号整数 `chart`、`format`，`series` 默认假 |

§18.3.1.68 与 §18.10.2.1–2 定义区域和字段引用。`pivotArea` 的 `field` 为有符号整数，`offset` 为相对区域左上角的 `ST_Ref`。可选的 `references` 至少有一条 `reference`。每条引用的 `field` 为可选无符号整数，允许零至多个 `x`，每个 `x` 的 `v` 是必填无符号整数。`format`、`conditionalFormat`、`pivotArea` 和 `reference` 可在末尾携带 `extLst`。

Part 1 §18.18.58 定义区域类型，缺省类型为 `normal`。Part 4 §15.7.1 额外允许 `topRight`，语义与 `topEnd` 相同。Strict 只允许后一种写法。

### Office 补充规定

以下条款来自 [MS-OI29500，2026-08-18 版](https://officeprotocoldocs-f5hpbjgea6b8gneq.b02.azurefd.net/files/MS-OI29500/%5bMS-OI29500%5d-260818.docx)。

- [§2.1.641](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/0258cf3b-6fa4-4c22-9af1-3f8983d3a381) 要求 `dataOnly` 与 `labelOnly` 不同时为真。XSD 中两者分别默认真、假。`pivotArea.field` 的特殊值为 -1 和 -2，其余值是从零开始的字段索引。`cacheIndex` 为真时 `fieldPosition` 小于 256，否则其上界与相应轴上的字段数有关。
- §2.1.803 说明 `reference.field` 用 4294967294 指代数据字段，`x` 指向 `dataFields` 中的项。这与 ECMA-376 §18.10.2.1 示例和无符号类型一致，该节属性说明中写作 -2。
- [§2.1.750](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/70202dcd-0bd1-40e1-ab4e-f468dd42dc0e) 要求 `scope` 为 `selection` 或 `data` 时，`type` 只能是 `all` 或 `none`。工作表上应有 `pivot` 为真的条件格式和优先级相同的规则。
- §2.1.746 将 `chartFormat.format` 指向图表中的 `pivotFmt`。ECMA-376 §18.10.1.12 正文则指向样式表的 `dxf`。§2.1.761 另指出 Excel 不支持 `action` 取 `drill` 和 `formula`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

使用 AppleScript 操作[报表筛选样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-table-page.xlsx)的副本。Sales 表的 B10 为 10。保留透视表格式，依次设置 B10 粗体、A10 填充色 `59A6DC`、B11 斜体、B10 数字格式 `0.00`。保存后 `formats` 依次写出 `dxfId` 3、2、1、0。首尾两条的区域相同。标签填色的区域写出 `dataOnly="0" labelOnly="1"`，总计斜体的区域写出 `grandRow="1" outline="0"`。

在上述副本的 B10 新建表达式条件格式 `=B10>5`，字体颜色设为 `811459`。分别使用三种作用范围保存副本。三次对象模型均报告透视表条件格式，优先级均为 1，XML 中 `type` 均省略。

| 作用范围 | scope | 区域中的引用 |
| --- | --- | --- |
| 所选单元格 | 省略 | 数据字段与字段 0 各有一个 `x`，均为 0 |
| 数据字段 | `data` | 仅数据字段，`x` 为 0 |
| 字段 | `field` | 数据字段的 `x` 为 0，字段 0 显式声明 `count="0" selected="0"`，无 `x` |

以上数据字段引用都写作 `field="4294967294" selected="0"`。在字段范围的副本上，以 A9:B11 为源创建簇状柱形图，将第一个系列填充色设为 `2B7E58`，保存为[三类格式样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/pivot-formats.xlsx)。

- 工作表的 `conditionalFormatting` 写出 `pivot="1" sqref="B10"`，`cfRule` 的优先级为 1。
- `chartFormat` 写出 `chart="0" format="0" series="1"`。图表的 `pivotFmt` 中 `idx` 为 0，填充色为 `2B7E58`。样式表的第一个 `dxf` 只包含数字格式 `0.00`。这组输出与 Office 补充规定一致。

脱敏后重开并重存，四项单元格格式、条件格式的字段范围及优先级读数不变。三类格式的属性和子元素一致。

### 边界输入读取与重存

从只设置了四项单元格格式的 Excel 副本出发，分别将 `dxfId="1"` 的区域替换为 `<pivotArea type="topEnd"/>` 和 `<pivotArea type="topRight"/>`。两份 Transitional 输入重存后均写为 `topRight`。

在三类格式样张的两个独立副本中，定位 `xl/pivotTables/pivotTable1.xml` 中首个带 `fieldPosition="0"` 的区域，设置 `cacheIndex="1"`。将 `fieldPosition` 改为 255 时可以打开，重存后该属性省略。改为 256 时出现恢复提示，选择“否”，没有重存件。

## 未实测范围

未实测 Windows、网页版、原生 Strict、OLAP 作用区域、`drill` 与 `formula` 动作、其他异常结构重存及透视表刷新后的最终显示效果。
