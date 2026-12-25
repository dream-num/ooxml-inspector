# 工作表表格定义（`xl/tables/table*.xml`）

启用汇总行后，Excel for Mac 16.115.3 原生写出的 `table/@ref` 扩展到汇总行，表内 `autoFilter` 仅覆盖表头与数据行。Excel for Mac 16.118.1 在无表头时把 `ref` 首行计入数据区，是否占用汇总行由 `totalsRowCount` 决定，`totalsRowShown` 记录显示历史。表头与汇总行恰好占满范围、任一行数为 2 或列定义数与范围宽度不符时，实测均提示修复，仅 `tableColumns/@count` 写错时则静默改回实际列数。

## 规范

依据 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 正文及 Part 1、Part 4 §A.2 的 `sml.xsd`。以下行列属性在 Strict 与 Transitional 中的类型和默认值相同。

### 范围与行数

- **规范明确**（Part 1 §12.3.21、§18.3.1.94–95、§18.5.1）。每张表各有一个定义 Part，数据在工作表中，引用方式见[工作表 `<tableParts>` 的定义](./worksheet/hyperlinks-dv-tables.md#规范)。Strict 的表格命名空间为 `http://purl.oclc.org/ooxml/spreadsheetml/main`，关系类型为 `http://purl.oclc.org/ooxml/officeDocument/relationships/table`。Transitional 对应为 `http://schemas.openxmlformats.org/spreadsheetml/2006/main` 与 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/table`。
- **正文与 XSD**（§18.5.1.2、§18.18.62、`CT_Table`）。必填 `id`（`unsignedInt`，正文要求非零且工作簿内唯一）、`displayName`（`ST_Xstring`）与 `ref`（`ST_Ref`，基于 `string`）。`ref` 是工作表中表格占用的 A1 范围，必须包含显示的汇总行。子元素依次为可选 `autoFilter`、可选 `sortState`、必需的一个 `tableColumns`、可选 `tableStyleInfo` 与可选 `extLst`。

| 可选属性 | XSD 类型与默认值 | §18.5.1.2 的含义 |
| --- | --- | --- |
| `headerRowCount` | `unsignedInt`，1 | 顶部实际显示的表头行数，0 表示不显示 |
| `totalsRowCount` | `unsignedInt`，0 | 底部实际显示的汇总行数，0 表示不显示 |
| `totalsRowShown` | `boolean`，true | 过去是否曾显示过汇总行 |
| `insertRow` | `boolean`，false | 是否显示插入行，正文建议仅在没有数据时显示 |

正文把是否支持大于 1 的两种行数交给应用决定，建议无多行功能时不超过 1。XSD 未把上限收窄到 1，也不校验行数之和与 `ref` 的关系。

**Office 补充约束**（[MS-OI29500 §2.1.680 f、h](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/bd61087c-09d4-4789-acf1-b7ee8234a373)）。`totalsRowCount=1` 要求 `totalsRowShown=true`，未规定逆命题。`ref` 行数须至少等于表头、插入行和汇总行的行数之和。省略 `insertRow` 时，这一下限允许表头与汇总行恰好占满范围。条款未说明违反约束时如何恢复。

### 列数与列名

- **规范明确**（§18.5.1.3–4、`CT_TableColumns`、`CT_TableColumn`）。`tableColumns` 收录所有列，可选 `count`（`unsignedInt`）计入查询定义列与用户定义列。`tableColumn` 至少一个，每列必填 `id`（`unsignedInt`）和 `name`（`ST_Xstring`），两者各自在表内唯一。列名用于表头显示和公式引用。[MS-OI29500 §2.1.681 a](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/8f4f8ebc-a085-4cef-bec9-6d6a40066513) 限制列名最长 255 个字符。
- 列可声明 `totalsRowFunction`（默认 `none`）和 `totalsRowLabel`。子元素依次为 `calculatedColumnFormula`、`totalsRowFormula`、`xmlColumnPr`、`extLst`，各至多一个，均可省略。
- **规范未说明**。XSD 不比较列名，也不校验 `count`、子元素数与 `ref` 列宽是否相等。正文未给出三者冲突时的恢复顺序。[MS-XLSX §2.2.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0) 的 `structure-reference` 文法用方括号包围列名，未给出列名大小写折叠算法。参见[结构化引用语法](./formula-syntax.md#4-结构化引用ms-xlsx-222)。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

本组原生写出的语言环境未记录。

参考[批注与汇总行表格样张](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)与[条件与表格样式样张](../../../packages/xlsx/tests/fixtures/excel-native/styles/conditional-table-formats.xlsx)。在 `comments-and-totals.xlsx` 中对 `A1:B3` 创建名为 `OrdersTable`、启用汇总行并应用 `TableStyleMedium9` 的表格后，Excel 写出 `xl/tables/table1.xml`：

```xml
<table id="1" name="OrdersTable" displayName="OrdersTable" ref="A1:B4" totalsRowCount="1">
  <autoFilter ref="A1:B3"/>
  <tableColumns count="2">
    <tableColumn id="1" name="Product" totalsRowLabel="Total"/>
    <tableColumn id="2" name="Price" totalsRowFunction="sum"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium9" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>
```

- 启用汇总行后，`table/@ref` 扩展为包含汇总行的 `A1:B4`（`totalsRowCount="1"`），表内 `<autoFilter ref="A1:B3"/>` 仅覆盖表头与数据行（不含汇总行）。
- 首列汇总默认写出 `totalsRowLabel="Total"`，末列数值列写出 `totalsRowFunction="sum"`，对应工作表 `B4` 单元格写出 `<f>SUBTOTAL(109,OrdersTable[Price])</f>`。
- 表格样式应用信息直接写在 `<tableStyleInfo>`（如 `showRowStripes="1"`），不展开到 `styles.xml` 的 `<tableStyles>` 中。

## Excel for Mac 16.118.1（16.118.26121929，zh_CN）实测

### 边界输入读取与重存

在[原生母本](../../../packages/xlsx/tests/fixtures/excel-native/tables/comments-and-totals.xlsx)的独立副本上逐次打开、读数并原位重存。原生母本正常打开，表格范围 `A1:B4`，表头 `A1:B1`，数据区 `A2:B3`，汇总行 `A4:B4`，两列。重存后上述表定义、筛选范围和 B4 公式不变。

**合成输入**均从该母本派生，保留表名 `OrdersTable` 和两列 `Product`、`Price`。以下用 H、T、S 依次表示 `headerRowCount`、`totalsRowCount`、`totalsRowShown`。除注明的差异外，均从 `ref="A1:B4"`、H/T/S 显式为 `1/0/1`、省略 `insertRow` 的对照开始。

- **常量对照**。去掉表内 `autoFilter`、两列的 `totalsRowLabel` 和 `totalsRowFunction`。移除 B4 的公式，保留数值 20，移除计算链及对应关系和内容类型声明。第 2–4 行依次为 `Book/15`、`Pen/5`、`Total/20`。
- **空行对照**。从常量对照删除工作表第 2、4 行的 `row` 元素，保留第 3 行原坐标。**仅表头对照**再移除第 3 行。同步收窄工作表 `dimension` 并整理共享字符串及其索引。调整表格 `ref` 时不移动工作表单元格。

**读数与分类**。通过 Excel 的 AppleScript 对象模型读取首个表格的 `range object`、`header row`、`cell table`、`total row`，分别对应整表、表头、数据区和汇总行，并以 `list rows` 的数量和逐行地址交叉核对数据区。地址省去绝对标记，`—` 表示返回 `missing value`。正常打开表示无提示且读数符合声明，重存时省略默认值的情况另行记录。静默改写表示无提示但声明内容改变。

下文的**弹窗修复**均指 Excel 提示“发现……中的部分内容有问题。是否让我们尽量尝试恢复?”。每次均选“否”并确认无残留弹窗和测试工作簿。故这些输入无打开后的对象模型读数或重存 XML，未验证同意恢复后的处理。

### 表头与汇总行

下表均正常打开，整表及重存 `ref` 均为 `A1:B4`，`list columns` 的数量为 2。重存列只列出 H、T、S 中实际写出的属性，其余均省略。

| 对照 | 输入 H/T/S | 表头 | 数据区 | 汇总行 | 重存 |
| --- | --- | --- | --- | --- | --- |
| 常量 | 1/0/1 | A1:B1 | A2:B4 | — | 全省略 |
| 常量 | 1/省略/1 | A1:B1 | A2:B4 | — | 全省略 |
| 常量 | 1/0/0 | A1:B1 | A2:B4 | — | S=0 |
| 常量 | 0/0/1 | — | A1:B4 | — | H=0 |
| 空行 | 1/0/1 | A1:B1 | A2:B4 | — | 全省略 |
| 空行 | 1/1/1 | A1:B1 | A2:B3 | A4:B4 | T=1 |
| 空行 | 0/1/1 | — | A1:B3 | A4:B4 | H=0、T=1 |

H=0 时第 1 行进入数据区，列名仍为 `Product` 和 `Price`。T=0 或省略时，S=1 不占用汇总行。反向测试中，空行对照从 `1/1/1` 只改为 `1/1/0` 即弹窗修复，与 Office 的单向约束一致。

**内容相关的差异**。常量对照从 `1/0/1` 或 `0/0/1` 只将 T 改为 1，均弹窗修复。此时末行已有 `Total/20` 且没有列汇总定义。空行对照在相同计数下均正常打开。未分离末行各单元格与列汇总定义的影响，不能仅由计数推断恢复原因。

### 空数据区与异常行数

仅表头对照的工作表只写出 A1、B1 两个单元格。下表每组只缩短 `ref` 一行，S 均为 1。

| H/T | 输入 `ref` | 打开结果 | 表头 / 数据区 / 汇总行 | 重存 XML |
| --- | --- | --- | --- | --- |
| 1/0 | A1:B2 | 正常打开 | A1:B1 / A2:B2 / — | `ref` 不变，H/T/S 全省略 |
| 1/0 | A1:B1 | 弹窗修复 | 无读数 | 未重存 |
| 1/1 | A1:B3 | 正常打开 | A1:B1 / A2:B2 / A3:B3 | `ref` 不变，仅保留 T=1 |
| 1/1 | A1:B2 | 弹窗修复 | 无读数 | 未重存 |

两项正常输入均读到 2 列、1 个数据行。即使 A2、B2 没有单元格记录，数据区仍占一行。两项弹窗输入在常量对照和空行对照中复测，结果相同。仅表头对照的 `A1:B1`、H/T=1/0 改用 S=0 也弹窗修复。

**规范与 Excel 的边界差异，需维护者确认**。上述两个等号情形满足 [MS-OI29500 §2.1.680 h](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/bd61087c-09d4-4789-acf1-b7ee8234a373) 的行数下限，但该版本 Excel 均提示恢复。该下限不足以保证无弹窗打开。

空行对照还测得以下结果，S 均为 1。四行范围内把任一计数改为 2 时，即使还可容纳数据也会弹窗修复。两项四行范围的输入在仅表头对照中复测，结果相同。

| `ref` | H/T | 条件 | 打开结果 |
| --- | --- | --- | --- |
| A1:B4 | 2/0 | 表头两行，未超出范围 | 弹窗修复 |
| A1:B1 | 2/0 | 表头两行，超过范围 | 弹窗修复 |
| A1:B4 | 1/2 | 汇总两行，合计未超出范围 | 弹窗修复 |
| A1:B1 | 1/1 | 两个计数各为 1，合计超过范围 | 弹窗修复 |

### 实际列数与声明计数

常量对照固定 `ref="A1:B4"`。少一列时删除第二个 `tableColumn`，多一列时在末尾追加 `<tableColumn id="3" name="Extra"/>`。分别改变子元素数和 `tableColumns/@count`，以区分两种不一致。

| 子元素数 | `count` | 打开结果 | 读数与重存 |
| --- | --- | --- | --- |
| 2 | 2 | 正常打开 | 两列，`count="2"` |
| 1 | 1 | 弹窗修复 | 未重存 |
| 3 | 3 | 弹窗修复 | 未重存 |
| 1 或 3 | 2 | 弹窗修复 | 未重存 |
| 2 | 1 或 3 | 静默改写 | 两列，`count` 改为 2 |

所有无弹窗输入均读到整表 A1:B4、表头 A1:B1、数据区 A2:B4、无汇总行。重存保留 `ref` 和两个列定义，省略 H/T/S。将 H 设为 0 以排除表头文字的影响，再测子元素数与 `count` 同为 1 或同为 3，仍均弹窗修复。

### 结构化引用与重名

每次从常量对照的独立副本开始，区分 Excel 内编辑与直接加载合成 XML。

| 操作 | Excel 读数 | 重存 |
| --- | --- | --- |
| 正常打开后，通过 AppleScript 设置表外 D1 的 `formula` 属性，写入 `=SUM(OrdersTable[pRiCe])` | 回读 `=SUM(OrdersTable[Price])`，待结果为 40（15 + 5 + 20）再保存 | D1 的 `f` 为 `SUM(OrdersTable[Price])`，`v` 为 40 |
| 正常打开后将 B1 改为 `Product` 或 `product` | 无弹窗，B1 与第二列名称立即分别变为 `Product2` 或 `product2` | B1 文本与第二个 `tableColumn/@name` 同步采用带后缀的名称 |
| H=0，只将第二个 `tableColumn/@name` 改为 `Other` | 正常打开，列名为 `Product`、`Other`，数据区 A1:B4 | 保留 `Other`，B1 仍为 `Price` |
| H=0，只将第二个 `tableColumn/@name` 改为 `Product` 或 `product` | 均弹窗修复 | 未重存 |

**区域文化边界，需维护者确认**。在本次简体中文环境下，通过 AppleScript 写入上述结构化引用公式时，Excel 忽略 ASCII 大小写，将 `pRiCe` 匹配到 `Price`。直接加载含重名列的合成 XML 时，Excel 判重也忽略 ASCII 大小写，`Product` 和 `product` 两种输入均触发修复提示。直接编辑表头时，Excel 则自动追加数字消除重名。未据此确定通用 Unicode 比较规则或多次冲突时的后缀分配算法。

## 未实测范围

当工作表 `<f>` 中的结构化引用与表定义中的列名大小写不一致时，未实测 Excel 直接加载该合成 XML 的行为。例如，表中列名为 `Price`，工作表 XML 中已含 `<f>SUM(OrdersTable[pRiCe])</f>`。

边界输入未实测 `insertRow="1"`、接受修复后的内容、其他语言环境和非 ASCII 列名。Windows Excel、Excel for the Web、Strict 写出、`<calculatedColumnFormula>`、`<totalsRowFormula>`、`<sortState>`、`tableType="xml"|"queryTable"` 与表级 `dxfId` 属性写出均未实测。
