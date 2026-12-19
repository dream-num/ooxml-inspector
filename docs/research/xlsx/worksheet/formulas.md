# 工作表公式与缓存值（`<f>` / `<v>`）

Excel 原生写出的 `<f>` 不含前导 `=`，实测普通、共享和数组公式带单个前导 `=` 时均能重算并在重存时去掉该符号，基础类型为 `ST_Xstring`（实测 Excel 打开时对 `<f>` 执行 `_xXXXX_` 解码）；缓存值类型由 `<c>` 的 `t` 属性标明：字符串结果走 `t="str"` 而非共享字符串，空字符串结果写自闭合 `<v/>`（区别于未缓存公式的无 `<v>`）。共享公式按单元格显式声明 `t="shared"` 与 `si` 归属（而非按主格 `ref` 几何覆盖），从属格省略正文或携带的正文均被主格覆盖，且 Excel 打开 XML 展开共享公式偏移越界时按 `1048576 × 16384` 网格取模回绕（不同于界面/对象模型复制公式时的 `#REF!` 坍缩）。实测多格数组的非首格可省略 `<f>`，也可携带无正文的 `<f ca="1"/>`；所测模拟运算表的非首格均省略 `<f>`；动态数组须同时具备 `cm` 指向 `XLDAPR` 与 `fDynamic="1"`。

## 规范

- **ECMA-376 Part 1 §18.3.1.40（`f`）、Strict / Transitional `sml.xsd`（`CT_CellFormula`）**：
  - [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) §18.3.1.40 要求字符节点存储公式表达式，示例为 `<f>SUM(C4:E4)</f>`。§18.17.2、§18.17.2.2 允许首个词法单元前有空格，`=` 是中缀比较符，不能作前缀。[MS-OI29500 §2.1.620](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/b5d1f58c-b1a1-4fcd-aaa0-ee7f4e8af9de) 未另行规定前导等号。
  - Strict 与 Transitional 的 `CT_CellFormula` 均基于 `ST_Formula`（§18.18.35），经 `ST_Xstring`（§22.9.2.19）派生自 `xsd:string`，XSD 本身没有排除前导等号的模式约束。
  - 属性：`t`（`ST_CellFormulaType`，§18.18.6，枚举 `normal` / `shared` / `array` / `dataTable`，默认 `normal`）、`ref`（`ST_Ref`，XSD 中 `use="optional"`，但 §18.3.1.40 正文要求对 `shared`、`array`、`dataTable` 主格必填）、`si`（`xsd:unsignedInt`，共享公式组索引）、`aca` / `ca` / `dt2D` / `dtr` / `del1` / `del2` / `bx`（`xsd:boolean`，默认 `false`）、`r1` / `r2`（`ST_CellRef`，模拟运算表输入单元格）。
- **共享公式归属与边界（ECMA-376 Part 1 §18.3.1.40 `si`）**：
  - 仅当单元格同时使用 `t="shared"` 与 `si` 时才属于共享公式组；
  - 若从属格携带公式正文，正文**必须被忽略**，由主格公式覆盖；
  - 若主格 `ref` 范围内的某个单元格未声明 `t="shared"` 与 `si`（例如纯值格或独立普通公式格），该单元格覆盖主格，前后其余从属格继续共享主格公式；
  - 落在主格 `ref` 之外但声明了 `t="shared"` 与 `si` 的单元格，其加载与处理为 **implementation-defined**；
  - 同表多个主格的 `ref` 不应重叠。
- **数组公式与动态数组（ECMA-376 Part 1 §18.17.2.7、`[MS-XLSX]` `CT_DynamicArrayProperties`）**：
  - 数组公式（`t="array"`）通过首格 `ref` 声明覆盖区域，区域内其余单元格不重复存储公式正文；
  - 动态数组由单元格 1-based 属性 `cm` 经 `xl/metadata.xml` 指向 `XLDAPR` 与 `<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>`（详见 [metadata.md](../metadata.md)）；`[MS-XLSX]` 要求读取方忽略 `fCollapsed`、写入方固定置 `0`。
- **缓存值 `<v>`**：公式单元格的 `<v>` 存储上次求值后的缓存结果；`<c>` 的 `t` 属性描述该缓存值的类型（数值省略 `t`、字符串用 `t="str"`、布尔用 `t="b"`、错误用 `t="e"`）。`<v>` 可省略（表示未缓存）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

#### 1. 普通公式、缓存值、共享公式与多格数组公式

[公式样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/formulas.xlsx)在 `A1:A4` 写入 `10, 20, 30, 40`，并在 `B1:B4`、`C1:C4`、`D1:D2` 写入普通公式、共享公式与数组公式，原位保存后的 `sheet1.xml` 片段：

```xml
<sheetData>
  <row r="1" spans="1:4">
    <c r="A1"><v>10</v></c>
    <c r="B1"><f>SUM(A1:A4)</f><v>100</v></c>
    <c r="C1"><f t="shared" ref="C1:C4" si="0">A1*2</f><v>20</v></c>
    <c r="D1"><f t="array" ref="D1:D2">A1:A2+1</f><v>11</v></c>
  </row>
  <row r="2" spans="1:4">
    <c r="A2"><v>20</v></c>
    <c r="B2" t="str"><f>IF(A1&gt;5,"OK","NO")</f><v>OK</v></c>
    <c r="C2"><f t="shared" si="0"/><v>40</v></c>
    <c r="D2"><v>21</v></c>
  </row>
  <row r="3" spans="1:4">
    <c r="A3"><v>30</v></c>
    <c r="B3" t="str"><f>IF(A1&gt;5,"","NO")</f><v/></c>
    <c r="C3"><f t="shared" si="0"/><v>60</v></c>
  </row>
  <row r="4" spans="1:4">
    <c r="A4"><v>40</v></c>
    <c r="B4" t="b"><f>A1&gt;5</f><v>1</v></c>
    <c r="C4"><f t="shared" si="0"/><v>80</v></c>
  </row>
</sheetData>
```

- 普通公式省略 `t`：`B1` 写出 `<f>SUM(A1:A4)</f>`，不含前导 `=`，数值缓存省略 `<c t>`。
- 字符串缓存走 `t="str"` 而非共享字符串：`B2` 直接在 `<v>` 内写出 `OK`，不写入 `sharedStrings.xml`。
- 空字符串缓存写自闭合 `<v/>`：`B3`（`=IF(A1>5,"","NO")`）写出 `t="str"` 与自闭合 `<v/>`，可与无 `<v>` 的未缓存公式区分。
- 共享公式主/从分工：主格 `C1` 携带 `t="shared" ref="C1:C4" si="0"` 与公式文本 `A1*2`；从属格 `C2:C4` 仅写自闭合 `<f t="shared" si="0"/>`（无公式文本），每格各自携带对应的缓存 `<v>`。
- 本例多格数组公式的非首格无 `<f>`：`D1` 写出 `<f t="array" ref="D1:D2">A1:A2+1</f><v>11</v>`，区域内其余格 `D2` 仅写出 `<c r="D2"><v>21</v></c>`，不含 `<f>` 元素。

#### 2. 多格/单格数组、动态数组、阻塞 `#SPILL!` 与模拟运算表（`t="dataTable"`）

[数组与模拟运算表样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/arrays-and-data-tables.xlsx)在 `Empty` 表写入多种数组/动态数组，在 `SingleCell` 表写入 1D 列、1D 行与 2D 模拟运算表，对象模型回读与写出 XML 对照如下：

| 位置与场景 | 写出 XML 片段 | 对象模型回读（`formula` / `has array` / `current array`） |
| --- | --- | --- |
| 多格 CSE 数组 `D1:D3` | `D1`: `<f t="array" ref="D1:D3">A1:A3*10</f>`；`D2`/`D3` 无 `<f>` | `D1:D3` 均为 `=A1:A3*10`、`has array = true`、`current array = $D$1:$D$3` |
| 单格 CSE 数组 `E1` | `<f t="array" ref="E1">SUM(A1:A3*2)</f>` | `=SUM(A1:A3*2)`、`has array = true`、`current array = $E$1` |
| 多格动态数组 `F1:F3` | `F1`: `cm="1"` + `<f t="array" ref="F1:F3">_xlfn.SEQUENCE(3,1)</f>`；`F2`/`F3` 无 `<f>` | `F1`: `=SEQUENCE(3,1)`、`has array = false`；`F2`/`F3`: `formula` 为空、`has array = false` |
| 单格动态数组 `G1` / `I1` | `G1`: `cm="1"` + `<f t="array" ref="G1">_xlfn.SEQUENCE(1,1)</f>`；`I1`: `cm="1"` + `<f t="array" ref="I1">_xlfn.UNIQUE(A1:A1)</f>` | 均 `has array = false`，`xl/metadata.xml` 为 `fDynamic="1" fCollapsed="0"` |
| `#SPILL!` 阻塞动态数组 `H1`（`H2="BLOCK"`） | `<c r="H1" t="e" cm="1" vm="1"><f t="array" aca="1" ref="H1" ca="1">_xlfn.SEQUENCE(3,1)</f><v>#VALUE!</v></c>` | `=SEQUENCE(3,1)`、`has array = false`；`vm="1"` 指向 `XLRICHVALUE` |
| 1D 列模拟运算表 `D3:D5` | `D3`: `<f t="dataTable" ref="D3:D5" dt2D="0" dtr="0" r1="A1" ca="1"/>`；`D4`/`D5` 无 `<f>` | `D3:D5` 均为 `=TABLE(,A1)`、`has array = true` |
| 1D 行模拟运算表 `G3:I3` | `G3`: `<f t="dataTable" ref="G3:I3" dt2D="0" dtr="1" r1="A1"/>`；`H3`/`I3` 无 `<f>` | `G3:I3` 均为 `=TABLE(A1,)`、`has array = true` |
| 2D 模拟运算表 `D9:E10` | `D9`: `<f t="dataTable" ref="D9:E10" dt2D="1" dtr="1" r1="A1" r2="A2" ca="1"/>`；其余格无 `<f>` | `D9:E10` 均为 `=TABLE(A1,A2)`、`has array = true` |

#### 3. 原生 5 行填充何时生成 `t="shared"`

在真实 Excel 中向 5 行区域原生批量写入相同模式公式并保存：
- 同表单元格引用（`=A1*2`）与常量定义名称（`=A1*LocalRate`）写出 `<f t="shared" ref="..." si="0">...</f>`；
- 跨表引用（`='Sheet 2'!A1`、`='S3'!A1`）、3D 引用（`=SUM('Sheet 2:S3'!A1)`）、表格结构化引用（`=SUM(OrdersTable[Price])+B2`、`=OrdersTable[@Price]+B2`）与指向区域的定义名称（`=A1+SalesTotal`）均逐格写出独立普通 `<f>`，不生成 `t="shared"`。

#### 4. 易失性 OFFSET 数组的从属格

[原生 OFFSET 样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/volatile-array-followers.xlsx)由 Excel for Mac 16.115.3（构建号 16.115.26112915）新建。在 `A1:A3` 依次写入 1、2、3，通过 AppleScript 分别向 `C1` 的 `formula2` 和 `D1:D3` 的 `formula array` 写入 `=OFFSET(A1,0,0,3,1)`。两列的值均为 1、2、3，脱敏副本重新打开后读数相同。

| 区域 | 对象模型 | `xl/worksheets/sheet1.xml` |
| --- | --- | --- |
| 动态数组 `C1:C3` | 仅 `C1` 的 `formula` 返回上述公式，`C2:C3` 为空，三格 `has array` 均为 `false` | `C1` 带 `cm="1"`，写出 `<f t="array" aca="1" ref="C1:C3" ca="1">OFFSET(A1,0,0,3,1)</f>` |
| 传统 CSE 数组 `D1:D3` | 三格 `formula` 均返回上述公式，`has array` 均为 `true` | `D1` 无 `cm`，写出 `<f t="array" aca="1" ref="D1:D3" ca="1">OFFSET(A1,0,0,3,1)</f>` |

两列非首格均写出 `<f ca="1"/>`，其后为各自的缓存值，如 `<c r="C2"><f ca="1"/><v>2</v></c>`。四个 `<f>` 均无正文，也没有 `t`、`ref` 或 `si`。

### OFFSET 动态数组对照重存

在[动态数组母本](../../../../packages/xlsx/tests/fixtures/excel-native/workbook/dynamic-array-metadata.xlsx)的副本中，将前三行替换为上述 A、C 两列的单元格，保留第 4 行起的内容、元数据与计算链。另一副本仅删除 `C2`、`C3` 的 `<f ca="1"/>`。同一版本 Excel 串行打开两份副本，均无修复提示。`C1:C3` 的 `formula`、`has array` 和值均与上表动态数组一致。重存后两份文件的 `C1` 均保留 `cm="1"`、数组范围与公式正文，`C2`、`C3` 均写出 `<f ca="1"/>` 和缓存值 2、3，省略该元素的对照组也补写了它。

### 边界输入读取与重存

#### 公式正文的前导等号

用 openpyxl 3.1.3 创建单表 Transitional 工作簿，设 `calcId="0"`、C1 为 21、C2 为 6。在独立副本的 `sheet1.xml` 中添加下表所列公式，结果格均预填 `<v>999</v>`，数组 E2 仅写缓存。逐份打开，读取对象模型的公式和值后强制保存。前四组均无修复弹窗。

| 输入 | 对象模型公式与值 | 重存结果格内容（按行） |
| --- | --- | --- |
| D1 `<f>=C1*2</f>` | `=C1*2` → 42 | `<f>C1*2</f><v>42</v>` |
| D1 `<f t="shared" ref="D1:D2" si="0">=C1*2</f>`，D2 `<f t="shared" si="0"/>` | `=C1*2` → 42，`=C2*2` → 12 | `<f t="shared" ref="D1:D2" si="0">C1*2</f><v>42</v>`，`<f t="shared" si="0"/><v>12</v>` |
| E1 `<f t="array" ref="E1:E2">=C1:C2*2</f>` | 两格均为 `=C1:C2*2`，依次为 42、12 | `<f t="array" ref="E1:E2">C1:C2*2</f><v>42</v>`，`<v>12</v>` |
| D1 `<f> =C1*2</f>` | `=C1*2` → 42 | `<f>C1*2</f><v>42</v>` |
| D1 `<f>==C1*2</f>` | 10 秒内未能按原文件名取得工作簿，未能核实是否弹窗 | 无重存结果 |


以下各组基于相应原生样张做单变量 XML 构造（移除 `calcChain.xml` 及其关系与内容类型），在 Excel 16.115.3 中打开、读取对象模型并（除表中标注外）重存验证：

#### 1. 合法边界输入（无修复弹窗）

| 场景 | 合成 XML 输入 | Excel 对象模型读数与重存表现 |
| --- | --- | --- |
| 无 `<v>` 未缓存共享公式 | `B1`: `<f t="shared" ref="B1:B2" si="0">A1*3</f>`；`B2`: `<f t="shared" si="0"/>`（均无 `<v>`） | 无弹窗打开，求值 `B1 = 21`（`=A1*3`）、`B2 = 24`（`=A2*3`）（仅验证打开与对象模型读数，未验证重存输出） |
| 2D 混合绝对/相对与整行/整列偏移 | `B2` (`ref="B2:C3"`): `A1+$A1+A$1+$A$1`；`D2` (`ref="D2:D3"`): `SUM(A1:A2)+SUM(Z:Z)+SUM($Z:AA)+SUM(10:10)+SUM($10:11)`；`E2` (`ref="E2:F2"`): `SUM(Z:AA)+SUM(10:11)` | `C2=B1+$A1+B$1+$A$1`、`B3=A2+$A2+A$1+$A$1`、`C3=B2+$A2+B$1+$A$1`；行偏移仅移整行相对端，列偏移仅移整列相对端 |
| 字符串转义与含数字函数名 | `LEN("A1""B2")`、`LOG10(100)+ATAN2(1,1)` 共享下移 | 原样保留，不误移字符串内容与函数名 |
| `<f>` 的 `ST_Xstring` 解码 | `<f>"A_x0041_B"</f>`、`<f>"A_x000A_B"</f>` | 读出 `="AAB"` 与含真实换行符的 `="A\nB"`，证实 Excel 对 `<f>` 执行 `ST_Xstring` 解码 |
| `ref` 内的纯值洞与普通公式覆盖 | `H2:H4` (`si="4"`，`A1*10`) 中 `H3` 写 `<v>999</v>`；`I2:I4` (`si="5"`，`A1*10`) 中 `I3` 写 `<f>123+4</f>` | `H3 = 999`、`I3 = =123+4`（不继承主格），`H4`/`I4` 继续展开为 `=A3*10` |
| 从属格携带非空正文 | `J2` (`ref="J2:J3" si="0"`): `A1*10`；`J3`: `<f t="shared" si="0">99999</f>` | 忽略 `99999`，读出 `J3 = =A2*10`；重存后 `J3` 写回自闭合 `<f t="shared" si="0"/>` |
| 主格非 `ref` 左上角但先于从属格 | `ref="B2:C3"`，主格在右上角 `C2`（`B1*2`），从属格在 `B3` / `C3` | 无弹窗打开，`B3` 按负列偏移 `(Δr=+1, Δc=-1)` 展开为 `=A2*2`，`C3` 为 `=B2*2` |
| **共享公式偏移越界（正/负方向）** | `A1:A2` `A1048576`；`B1:B2` `SUM(A1048575:A1048576)`；`C1:D1` `XFD1`；`E1:F1` `SUM(XFC1:XFD1)`；`G1:G2` `SUM(1048576:1048576)`；`H1:I1` `SUM(XFD:XFD)`；`C2` (`ref="B2:C3"`) `A1+1` 移至 `B3` | **不坍缩为 `#REF!`，全部按 `1048576 × 16384` 取模回绕**：分别读出 `A1`、`SUM(A1048576:A1)`（端点不重排）、`A1`、`SUM(XFD1:A1)`、`SUM(1:1)`、`SUM(A:A)`、`XFD2+1`（注：此为 Excel XML 加载共享公式特有行为，区别于 [formula-syntax.md](../formula-syntax.md#3-引用偏移与越界退化) 中 `copy range` 的 `#REF!` 坍缩） |
| 数组区域内省略中间 `<c>` | `D1`: `<f t="array" ref="D1:D3">A1:A3+1</f><v>11</v>`；`<sheetData>` 省略 `D2`；`D3`: `<v>31</v>` | 无弹窗打开，`D2` 仍归属 `$D$1:$D$3`（`has array = true`、`formula = =A1:A3+1`），重存后补写 `<c r="D2"><v>0</v></c>` |
| 非动态 `cm` 元数据 | `C1` (`cm="1"` 指向自定义 `CUSTOMMETA`)、`D1` (`cm="2"` 指向 `XLDAPR` 但 `fDynamic="0"`) 均为 `t="array"` | 无弹窗打开，两者均按传统 CSE 数组处理（`has array = true`、`current array` 为对应 `ref`），重存原样保留 |

#### 2. 触发修复弹窗的异常输入

以下单变量输入在 Excel 16.115.3 打开时均弹出工作簿修复提示（“发现……中的部分内容有问题。是否让我们尽量尝试恢复？”）：

| 异常输入 | 选择“是”修复后的观测结果 |
| --- | --- |
| 共享从属格落在主格 `ref` 之外（`C2` `ref="C2:C3"`，`C4` 带 `si="0"`） | `C2:C3` 保留，`C4` 被替换为 `=#N/A` |
| 共享主格省略 `ref`（`C1` `<f t="shared" si="0">A1*2</f>`，`C2` `<f t="shared" si="0"/>`） | `C1` 与 `C2` 公式均被清除 |
| 共享从属格在 XML 中先于主格出现（`C1` 带 `si="0"`，`C2` 带 `ref="C1:C3" si="0"`） | `C1` 被清除，`C2:C3` 保留 |
| 孤儿 `si`（`C2` 带 `t="shared" si="9"`，表内无对应主格） | `C2` 公式被清除 |
| 重复 `si` 主格（`C1` `ref="C1:C2" si="0"` 与 `D1` `ref="D1:D2" si="0"`） | 仅保留首个主格组 `C1:C2`；`D1` 被清除，`D2` 变为 `=#N/A` |
| 跨表 / 3D / 表格结构化引用强制写 `t="shared"`（`'Sheet 2'!A1`、`SUM('Sheet 2:S3'!A1)`、`OrdersTable[[#This Row],[Price]]+B2`、`SUM(OrdersTable[Price])+B2`） | 跨表与 3D 公式被清除，表格结构化引用变为 `=#N/A` |
| `cm="1"` 存在但包内缺失 `xl/metadata.xml` | 修复后移除 `cm` 关联并降级为传统 CSE 数组（`has array = true`） |

## 未实测范围

前导等号实验未实测孤立的 `=`、其他空白字符、动态数组或共享与数组公式等号前带空格的情形。

本次 OFFSET 对照未覆盖其他易失性函数、模拟运算表从属格带空 `<f>`、数组从属格带 `<f/>` 或显式 `t="normal"` 的输入。

Windows Excel、Excel for the Web、Strict 命名空间写出、未缓存共享公式的重存输出、`bx="1"`、`del1` / `del2`（模拟运算表输入格被删除）、外部链接 `[1]Sheet1!A1` 强行写成 `t="shared"` 以及同表两个主格 `ref` 重叠均未实测。动态数组 `xl/metadata.xml` 区块结构另见 [metadata.md](../metadata.md)，公式表达式文法与 `copy range` 偏移规则见 [formula-syntax.md](../formula-syntax.md)。
