# 公式语法、运算符优先级与引用偏移

SpreadsheetML 公式在 XML 中固定以不含前导 `=` 的 A1 形式存储（[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.17.6.1）。真实 Excel 在运算符优先级与一元/后缀规则上存在多处偏离或扩展：空格交集优先级高于逗号联合，且接受一元 `+`、连续后缀 `%`、溢出后缀 `#`、`LAMBDA` 高阶调用与链式 `:`。引用偏移越界时，静态矩形区域整体坍缩为单个 `#REF!`，跨表/3D 引用保留表前缀（如 `Sheet2!#REF!`），动态范围与双前缀范围仅将越界端点替换为 `#REF!`。

单元格 `<f>` 元素属性、共享公式主从结构与缓存 `<v>` 另见 [worksheet/formulas.md](./worksheet/formulas.md)，表格定义见 [table.md](./table.md)。

## 规范

依据 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.17 与 [MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2c5dee00-eff2-4b22-92b6-0738acd4475e) §2.2.2：

### 1. 基础词法与常量（ECMA-376 Part 1 §18.17.2.1、§18.17.3、§18.17.5）

- **数字常量**：支持整数、小数（含前导小数点 `.5` 与尾随小数点 `5.`）及科学计数法（`e`/`E` + 可选 `+`/`-` + 数字）；精度默认遵循 IEEE 754 双精度（§18.17.5.2），消费端不得因字面量位数过长报错（§18.17.2.1）。
- **字符串常量**：以 `"` 定界，内部双引号通过连续 `""` 转义；字符集遵循 W3C XML 1.0 `Char`（§2.2）。
- **布尔常量**：`TRUE`、`FALSE`（大小写不敏感）。
- **经典错误常量（§18.17.2.1、§18.17.3）**：固定 8 项：`#DIV/0!`、`#N/A`、`#NAME?`、`#NULL!`、`#NUM!`、`#REF!`、`#VALUE!`、`#GETTING_DATA`。
- **数组常量（§18.17.2.1）**：`{` 与 `}` 定界，`,` 分隔列，`;` 分隔行（XML 存储中固定使用美式 `,` 与 `;`，不受区域设置影响）。禁止嵌套数组常量，禁止各行长度不等；元素中的数字允许紧跟前缀运算符。

### 2. 运算符与优先级（ECMA-376 Part 1 §18.17.2.2）

- 规范将运算符分为四类：引用（`:`、`,`、空格）、算术（一元 `-`、后缀 `%`、`^`、`*`/`/`、`+`/`-`）、文本拼接（`&`）与比较（`=`、`<>`、`<`、`<=`、`>`、`>=`）；同级左结合。
- **规范与 Excel 冲突点（已实测）**：
  1. **引用运算符优先级**：§18.17.2.2 表格将 `,`（联合）排在空格（交集）之前；真实 Excel 中空格交集优先级高于 `,` 联合。
  2. **一元 `+` 缺失**：§18.17.2.2 的 `prefix-operator` 仅列出 `-`，未列出 `+`；真实 Excel 同时接受一元 `+`（如 `+A1`、`+-5`）。
  3. **现代运算符缺失**：溢出后缀 `#`（spilled range operator）与显式隐式交集前缀 `@`（implicit intersection operator）未在 ECMA-376 第 4 版收录，由 `[MS-XLSX]` §2.2.2 及动态数组扩展引入。

### 3. 单元格引用、名称、函数与网格上限（ECMA-376 Part 1 §18.17.2.3–18.17.2.5、§18.17.5.1、§18.17.6.1）

- **A1 存储不变量（§18.17.6.1）**：无论 `workbook.xml` 的 `<calcPr refMode="R1C1"/>` 取值如何，XML 中存储的单元格引用一律采用 A1 形式。
- **A1 引用形态（§18.17.2.3.1）**：单格（`A1`、`$A1`、`A$1`、`$A$1`）、整行（`1:3`、`$1:3`）、整列（`A:C`、`$A:C`），列字母大小写不敏感，行号非零。
- **工作表与外部工作簿前缀（§18.17.2.3）**：支持 `Sheet1!`、3D 表范围 `Sheet1:Sheet3!`、外部工作簿 1-based 索引 `[1]Sheet1!` 与 `[1]Sheet1:Sheet3!`；`sheet-name-character` 从 `character` 排除运算符、单引号、方括号、反斜杠和问号，与 §18.17.2.5 的名称产生式不同。Part 1 的 `sml.xsd` 仅将 `ST_Formula` 限制为 `ST_Xstring`，未逐字符规定 Excel 的引号选择。含 ASCII 空格的前缀整体用单引号包裹，表名中的 `'` 通过 `''` 转义（如 `'Q1''s Data'!A1`、`'[1]Sheet 1:Sheet 3'!A1`）。
- **网格上限与名称消歧（§18.17.5.1）**：标准网格为 `A1–XFD1048576`（16384 列 × 1048576 行）。落在 `A1–XFD1048576` 范围内的标识符禁止作为定义名称，必须解释为单元格引用；后跟 `(` 时始终解释为函数调用（例如 `LOG10` 为单元格引用，`LOG10(...)` 为函数调用）；超出该范围的标识符（如 `XFE1`、`LOGO1000`）按定义名称解释。
- **函数名与定义名称（§18.17.2.4、§18.17.2.5）**：名称首字符为字母、`_` 或 `\`，后续可含字母、数字、`_`、`.`，均大小写不敏感；单字母 `C` / `c` 与 `R` / `r` 为 R1C1 保留字，禁止作为定义名称。`[MS-XLSX]` 扩展使用 `_xlfn.`、`_xlws.`、`_xlpm.` 等兼容前缀存储新增函数与参数名。

### 4. 结构化引用（`[MS-XLSX]` §2.2.2）

- **规范归属**：结构化引用不在 ECMA-376 §18.17.2 中定义，由 `[MS-XLSX]` §2.2.2 的 ABNF 文法定义：
  - `structure-reference = [table-identifier] intra-table-reference`，其中 `table-identifier = [book-prefix] table-name`（表内公式可省略表名）。[§2.2.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0) 的 `book-prefix` 由方括号内的数字索引和尾随 `!` 组成，如 `[1]!Table1[Amount]`，未列出带引号的盘符路径。
  - 特殊项说明符（item specifier）：`[#All]`、`[#Data]`、`[#Headers]`、`[#Totals]`、`[#This Row]`。允许组合列表：`[#Headers],[#Data]` 与 `[#Data],[#Totals]`。Excel 界面公式栏中的 `@` 当前行简写仅存在于界面层，XML 存储固定序列化为 `[#This Row]`。
  - 列与列范围：单列 `[Col]`、列范围 `[ColA]:[ColC]` 或空括号 `[]`，可与特殊项说明符组合为 `Table1[[#Headers],[#Data],[ColA]:[ColC]]`。
  - 列名特殊字符转义：`[MS-XLSX]` §2.2.2 定义 `escape-column-character = tick / "[" / "]" / "#"`（其中 `tick = %x27`，通过前导单引号转义为 `''`、`'[`、`']`、`'#`）；`@` 不在 `escape-column-character` 集合中，在 OOXML XML 中属于普通字面列名字符。
- **规范留白**：`[MS-XLSX]` §2.2.2 的顶层表达式 ABNF 未编码运算符优先级，存在语法二义性，解析器须结合运算符优先级表消歧。

## Excel for Mac 16.115.3（16.115.26112915）实测

在安装 Microsoft Excel 的 macOS 环境下运行 `python3 docs/research/xlsx/probe-formula-syntax.py`（[probe-formula-syntax.py](./probe-formula-syntax.py)，纯 Python 标准库调用 `osascript`），在内存工作簿（`Sheet1`、`Sheet2`、`Q1's Data`）中写入公式并回读 `formula` 与 `value`，通过原生 `copy range` 执行行列偏移测试，结束后以 `saving no` 关闭，不落盘外部样张。

### 1. 运算符优先级与一元/后缀运算符

在 `Sheet1!A1:E1` 填入 `1, 2, 3, 4, 5`，`Sheet2!A1:B1` 填入 `100, 200`，`'Q1''s Data'!A1` 填入 `777`：

| 输入公式 | 对象模型回读公式 | 求值结果 | 验证结论 |
| --- | --- | --- | --- |
| `=AREAS((A1:B1,C1:D1 D1:E1))` | `=AREAS((A1:B1,C1:D1 D1:E1))` | `2` | 空格交集优先级高于 `,` 联合：解析为 `(A1:B1) ∪ (C1:D1 ∩ D1:E1)` |
| `=AREAS(((A1:B1,C1:D1) D1:E1))` | `=AREAS(((A1:B1,C1:D1) D1:E1))` | `1` | 显式括号改变结合后仅剩 `D1` 单个区域 |
| `=SUM((A1:B1,C1:D1 D1:E1))` | `=SUM((A1:B1,C1:D1 D1:E1))` | `7` | `1+2 + 4 = 7`，验证空格交集优先于 `,` 联合 |
| `=SUM(((A1:B1,C1:D1) D1:E1))` | `=SUM(((A1:B1,C1:D1) D1:E1))` | `4` | 括号强制联合先于交集，仅求交集 `D1 = 4` |
| `=-2^2` | `=-2^2` | `4` | 一元 `-` 优先级高于 `^`（按 `(-2)^2` 计算） |
| `=2^-3` | `=2^-3` | `0.125` | `^` 右操作数允许一元 `-`（按 `2^(-3)` 计算） |
| `=-2^-3` | `=-2^-3` | `-0.125` | 按 `(-2)^(-3)` 计算 |
| `=10%^2` | `=10%^2` | `0.01` | 后缀 `%` 优先级高于 `^` |
| `=-10%^2` | `=-10%^2` | `0.01` | 按 `(-(10%))^2` 计算 |
| `=10%%` | `=10%%` | `0.001` | 允许连续后缀 `%` |
| `=+A1` / `=--5` / `=+-5` | 原样保留 | `1` / `5` / `-5` | 支持一元 `+` 与连续一元 `+/-` |
| `=SUM({-1,+2,3})` | `=SUM({-1,2,3})` | `4` | 数组常量接受数字前缀 `+` 并在回读时剥离 `+` |
| `={1;2,3}` | 拒绝（单元格置空） | — | 行宽不等的非矩形数组常量被拒绝 |

### 2. 空白、引用消歧与现代语法

| 输入公式 | 对象模型回读公式 | 求值结果 | 验证结论 |
| --- | --- | --- | --- |
| `=SUM( A1 : B1 )` | `=SUM( A1:B1 )` | `3` | `:` 两侧的空格视为普通空白而非交集运算符 |
| `=SUM(A1:C1   B1:D1)` | `=SUM(A1:C1   B1:D1)` | `5` | 多个连续空格作为单个交集运算符 |
| `=SUM((A1:C1)  (B1:D1))` | `=SUM((A1:C1)  (B1:D1))` | `5` | 括号表达式之间以空白构成交集运算符 |
| `=SUM(A1:B1:C1)` | `=SUM(A1:B1:C1)` | `6` | 接受链式 `:` 范围运算符 |
| `=SUM(Sheet2!A1:Sheet2!B1)` | `=SUM(Sheet2!A1:Sheet2!B1)` | `300` | 接受 `:` 两端均带工作表前缀 |
| `=SUM(Sheet1:Sheet2!A1)` | `=SUM(Sheet1:Sheet2!A1)` | `101` | 3D 表范围引用 |
| `='Q1''s Data'!A1` | `='Q1''s Data'!A1` | `777` | 引号表名内 `''` 转义 |
| `=LOG10(100)` / `=LOG10` | 原样保留 | `2` / `0` | 后跟 `(` 为函数，独立出现为合法单元格 `LOG10` |
| `=XFD1` / `=XFE1` | 原样保留 | `0` / 错误（`#NAME?`） | `XFD1` 为合法单元格，`XFE1` 超出列上限按名称解析 |
| `=1e2+1.5E-1+.5+5.` | `=100+0.15+0.5+5` | `105.65` | 接受科学计数法、前导 `.` 与尾随 `.` 数字字面量 |
| `=LET(x,10,x*2)` | `=LET(x,10,x*2)` | `20` | 支持 `LET` 绑定语法 |
| `=LAMBDA(x,x+1)(5)` | `=LAMBDA(x,x+1)(5)` | `6` | 支持高阶调用（调用表达式作为被调方） |
| `=SUM(C5#:D5)`（前置 `C5=SEQUENCE(3)` 经传统 `formula` 写入未多格溢出得 `1`，`D5=SUM(C5#)` 得 `1`） | `=SUM(C5#:D5)` | `2` | 溢出后缀 `#` 可作为 `:` 范围运算符的左操作数 |
| `=INDEX(A1:E1,,3)` | `=INDEX(A1:E1,,3)` | `3` | 支持连续逗号间的省略参数 |
| `=#GETTING_DATA` / `=#N/A` | 原样保留 | 错误值 | 本次实测两项均被接受（其余 6 种经典错误依据 §18.17.2.1，未逐一实测） |
| `=#SPILL!`、`=#CALC!`、`=#FIELD!`、`=#CONNECT!`、`=#BLOCKED!`、`=#UNKNOWN!` | 均被置空（无异常） | — | 通过传统 `formula` 赋值通道直接写入 6 种新错误字面量未被接受（未测 XML `<f>` 直读） |

### 3. 引用偏移与越界退化

通过 Excel 原生 `copy range` 将源单元格公式复制到目标单元格，观察到的写入回读与偏移回读如下（其中整行/整列满跨度引用 `A1:XFD1`、`A1:A1048576` 在写入源格时即被 Excel 归一化为 `1:1`、`A:A`；倒置区间 `A2:B1` 在写入源格时即被归一化为 `A1:B2`）。注：此节反映 Excel 复制单元格公式时的 `#REF!` 坍缩行为；直接从 `.xlsx` XML 加载 `<f t="shared" si="..."/>` 时，Excel 对偏移越界采用按 `1048576 × 16384` 网格取模回绕，详见 [worksheet/formulas.md](./worksheet/formulas.md#1-合法边界输入无修复弹窗)。

| 源公式（源格 → 目标格） | 偏移 `(Δr, Δc)` | 目标格回读公式 | 规则归纳 |
| --- | --- | --- | --- |
| `=A1+$B1+A$1+$B$1+LOG10(100)+LEN("A1")`（`A8→A9`） | `(+1, 0)` | `=A2+$B2+A$1+$B$1+LOG10(100)+LEN("A1")` | 仅偏移非 `$` 锁定维；函数名 `LOG10` 与字符串 `"A1"` 不变 |
| `=SUM(XFD1048576)`（`B8→B9`） | `(+1, 0)` | `=SUM(#REF!)` | 单格行上溢 → `#REF!` |
| `=SUM(XFD1)`（`C8→D8`） | `(0, +1)` | `=SUM(#REF!)` | 单格列上溢 → `#REF!` |
| `=A1`（`C12→C11` / `D12→C12`） | `(-1, 0)` / `(0, -1)` | `=#REF!` | 单格行/列下溢（`< 1`）→ `#REF!` |
| `=SUM($A$1:XFD1)`（`E8→F8`） | `(0, +1)` | `=SUM(#REF!)` | 静态区域单端上溢 → 整个区域坍缩为单个 `#REF!` |
| `=SUM(A1:$C$1)`（`E12→E11` / `F12→E12`） | `(-1, 0)` / `(0, -1)` | `=SUM(#REF!)` | 静态区域单端下溢 → 整个区域坍缩为单个 `#REF!` |
| `=SUM(1048575:1048576)`（`J8→J9`） | `(+1, 0)` | `=SUM(#REF!)` | 整行范围单端上溢 → 坍缩为 `#REF!` |
| `=SUM(1:$5)`（`G12→G11`） | `(-1, 0)` | `=SUM(#REF!)` | 整行范围单端下溢 → 坍缩为 `#REF!` |
| `=SUM(XFC:XFD)`（`K8→L8`） | `(0, +1)` | `=SUM(#REF!)` | 整列范围单端上溢 → 坍缩为 `#REF!` |
| `=SUM(A:$C)`（`I12→H12`） | `(0, -1)` | `=SUM(#REF!)` | 整列范围单端下溢 → 坍缩为 `#REF!` |
| `=SUM(Sheet2!XFD1048576)`（`G8→G9`） | `(+1, 0)` | `=SUM(Sheet2!#REF!)` | 跨表单格越界 → 保留表前缀，坐标变为 `#REF!` |
| `=SUM(Sheet2!A1:B2)`（`J12→J11`） | `(-1, 0)` | `=SUM(Sheet2!#REF!)` | 跨表静态区域越界 → 保留表前缀，区域坍缩为 `#REF!` |
| `=SUM('Q1''s Data'!XFD1)`（`H8→I8`） | `(0, +1)` | `=SUM('Q1''s Data'!#REF!)` | 引号表名越界 → 保留引号表前缀 |
| `=SUM(Sheet2!1048576:1048576)`（`M8→M9`） | `(+1, 0)` | `=SUM(Sheet2!#REF!)` | 跨表整行越界 → 保留表前缀 |
| `=SUM(Sheet1:Sheet2!A1)`（`K12→K11`） | `(-1, 0)` | `=SUM(Sheet1:Sheet2!#REF!)` | 3D 引用越界 → 保留 3D 表前缀 |
| `=SUM(A1#)`（`L12→L13` / `M12→M11`） | `(+1, 0)` / `(-1, 0)` | `=SUM(A2#)` / `=SUM(#REF!#)` | 溢出后缀 `#` 保留，仅偏移或退化其操作数 |
| `=SUM(A1:INDEX(B:B,1))`（`N12→N11`） | `(-1, 0)` | `=SUM(#REF!:INDEX(B:B,1))` | 非静态区域（右端为表达式）：仅越界端点变为 `#REF!`，保留 `:` |
| `=SUM(A1:B1:C1)`（`O12→O11`） | `(-1, 0)` | `=SUM(#REF!:#REF!)` | 链式 `:` 左结合：`(A1:B1)` 整体坍缩为 `#REF!`，右端 `C1` 变为 `#REF!`，外层 `:` 保留 |
| `=SUM(A2:B1:C2)`（`P12→P11`，写入源格后归一化回读为 `=SUM(A1:B2:C2)`） | `(-1, 0)` | `=SUM(#REF!:C1)` | 左静态区 `(A1:B2)` 坍缩为 `#REF!`，右端 `C2→C1` 保留 |
| `=SUM(Sheet2!A1:Sheet2!B2)`（`Q12→Q11`） | `(-1, 0)` | `=SUM(Sheet2!#REF!:Sheet2!B1)` | 两端均带前缀时按两个独立引用处理，各自偏移并保留 `:` |
| `=SUM(A1 B2)` / `=SUM(B2 A1)` / `=SUM(A1:B2 A2:C3)`（`F16→F15` / `G16→G15` / `H16→H15`） | `(-1, 0)` | `=SUM(#REF! B1)` / `=SUM(B1 #REF!)` / `=SUM(#REF! A1:C2)` | 空格交集单端越界仅替换为 `#REF!`；另测 XML 直读接受 `#REF!` 参与交集，拒绝 `#DIV/0!`（其余错误字面量未逐一实测） |
| `=SUM(1:2:4:5)` / `=SUM(Sheet2!1:2:4:5)`（`I16→I15` / `J16→J15`） | `(-1, 0)` | `=SUM(#REF!:3:4)` / `=SUM(Sheet2!#REF!:3:4)` | 成对整行范围相连时左侧坍缩为 `#REF!`、右侧独立偏移；3 端点整行范围在 XML 直读中触发修复弹窗 |
| `=SUM(A:B:D:E)` / `=SUM(Sheet2!A:B:D:E)`（`L16→K16` / `N16→M16`） | `(0, -1)` | `=SUM(#REF!:C:D)` / `=SUM(Sheet2!#REF!:C:D)` | 成对整列范围相连时左侧坍缩为 `#REF!`、右侧独立偏移；3 端点带 `$` 列触发修复弹窗，无 `$` 孤立列若为合法名称则按名称解析，受限单字母 `C` / `R` 触发修复弹窗 |

注：上表「另测 XML 直读」结论未收入内存工作簿脚本 [probe-formula-syntax.py](./probe-formula-syntax.py)，均通过独立合成最小 `.xlsx`（含 `Sheet1`、`Sheet2`，公式写入 `Sheet1!F10`）在 Excel 16.115.3 中打开重存验证——接受并原样保留 `SUM(#REF! B1)`、`SUM(B1 #REF!)`、`SUM(#REF! #REF!)`、`SUM(1:2:4:5)`、`SUM(A:B:D:E)`、`SUM(Sheet2!1:2:4:5)`、`SUM(#REF!:4:4)`、`SUM(#REF!:B:B)`、`SUM(C:C)`、`SUM(R:R)`、`SUM(D)`（求值 `#NAME?`）、`SUM(A:B:D)`（求值 `#NAME?`，右端 `D` 按未定义名称解析）；触发工作簿修复对话框拒绝 `SUM(#DIV/0! B1)`、`SUM(1:3:5)`、`SUM(1:3:$5)`、`SUM(Sheet2!1:3:5)`、`SUM(A:B:$C)`、`SUM(#REF!:4)`、`SUM(4:#REF!)`，以及含 ECMA-376 §18.17.2.5 受限单字母名称 `C` / `R` 的 `SUM(C)`、`SUM(R)`、`SUM(A:B:C)`、`SUM(Sheet2!A:B:C)`、`SUM(A:B:R)`。

### 4. 结构化引用特殊字符转义与 XML 存储形态

在安装 Microsoft Excel 的 macOS 环境下运行 `python3 docs/research/xlsx/probe-structured-ref.py`（[probe-structured-ref.py](./probe-structured-ref.py)，构造含 `Table1` 表头 `Amount`、`Amount(+@)`、`A]@B`、`@Rate`、`@`、`#Count`、`Item #1`、`Price [USD]`、`Q1's` 的合成最小 `.xlsx`，经 Excel 打开、计算并重存，无修复弹窗）：

| 输入通道与原文 | 重存后 XML `<f>` | 求值结果 | 验证结论 |
| --- | --- | --- | --- |
| XML `SUM(Table1[Amount])` | `SUM(Table1[Amount])` | `11` | 常规列名基线对照 |
| XML `SUM(Table1[Amount(+@)])` / `SUM(Table1[[#Data],[Amount(+@)]])` | 原样保留 | `22` / `22` | 列名内部 `@` 在单列与嵌套引用中均不转义 |
| XML `SUM(Table1[A']@B])` | `SUM(Table1[A']@B])` | `33` | `]` 须转义为 `']`，`@` 不转义 |
| XML `SUM(Table1['#Count])` / `SUM(Table1[Item '#1])` | 原样保留 | `55` / `66` | `#` 无论开头或内部均须转义为 `'#`（另测未转义 `SUM(Table1[Item #1])` 在打开时触发修复弹窗） |
| XML `SUM(Table1[Price '[USD']])` / `SUM(Table1[Q1''s])` | 原样保留 | `77` / `88` | `[`、`]`、`'` 均须转义为 `'[`、`']`、`''` |
| XML `SUM(Table1['@Rate])` / `SUM(Table1['@])` | `SUM(Table1[@Rate])` / `SUM(Table1[@])` | `44` / `108` | 打开期兼容 `'@`，重存时剥离 `'` 并按字面列名 `@Rate` / `@` 写出 |
| XML `SUM(Table1[[#Data],['@Rate]])` / `SUM(Table1[[@Rate]:[@]])` | `SUM(Table1[[#Data],[@Rate]])` / 原样保留 | `44` / `152` | 内层括号中 `@` 同样按字面列名处理 |
| XML `SUM(Table1[])` | `SUM(Table1[])` | `504` | 空括号引用整个表格数据区 |
| XML `Table1[@Rate]` / `Table1[@]`（与表数据第 2 行同行） | `Table1[[#This Row],[@Rate]]` / `Table1[[#This Row],[@]]` | `40` / `99` | XML 中的 `@Rate` / `@` 解析为字面列名而非 `@` 当前行简写 |
| XML `Table1[@Amount]`（仅存在列 `Amount`，无 `@Amount` 列） | `#REF!` | `#REF!` | XML `<f>` 不将 `@` 识别为当前行简写；列不存在时退化为 `#REF!` |
| XML `Table1[@[Unit Price]]` / `[@[Unit Price]]` / `SUM(Table1[@[Amount]:[Unit Price]])` / `Table1[@[Amount]]` | 拒绝（触发修复弹窗） | — | XML `<f>` 不识别 `@[...]` 简写，打开时均弹出工作簿修复对话框 |
| 对象模型 `formula` `=Table1[@Amount]*2` / `=SUM(Table1[@[Amount]:[Item '#1]])` / `=SUM(Table1[@])` | `Table1[[#This Row],[Amount]]*2` / `SUM(Table1[[#This Row],[Amount]:[Item '#1]])` / `SUM(Table1[#This Row])` | `20` / `309` / `459` | 经对象模型 `formula`（界面语法）写入的 `@` 当前行简写在写盘 XML 时固定展开为 `[#This Row]` |

注：上表会触发 Excel 修复对话框的 5 个失败用例（未包含在无弹窗脚本 [probe-structured-ref.py](./probe-structured-ref.py) 中）均以独立合成最小 `.xlsx` 验证——`SUM(Table1[Item #1])` 复用上述 `Table1` 表头置于表外行 5；4 组 `@[...]` 用例构造 `Table1`（`A1:C3`，表头 `Amount`、`Unit Price`、`Calc`），`[@[Unit Price]]` 置于表内 `C2`，其余 3 组置于表外同行 `D2`。

### 5. 外部工作簿与工作表前缀结构化引用

在安装 Microsoft Excel 的 macOS 环境下运行 `python3 docs/research/xlsx/probe-external-structured-ref.py`（[probe-external-structured-ref.py](./probe-external-structured-ref.py)，全程无弹窗），分为两组合成实验：
- **双工作簿外部测试**：源工作簿（记作 `<src>`，`Sheet1` 含 `Table1` 数据 `A1:B3`，`Amount = [10, 5]`、`Unit Price = [25, 15]`，另含空表 `Sheet2`）保持打开状态，在目标工作簿 `B2:B4` 通过对象模型原生写入外部表公式并保存，随后基于该目标工作簿（保留有效 `externalLink1`）替换 `B2` 执行 XML 直读重存；
- **独立单工作簿本地测试**：`Sheet1` 含 3 列 `Table1`（`A1:C3`，表头 `Amount`、`Unit Price`、`Calc`），另含空表 `Sheet2`；将工作表/3D 前缀显式表名用例置于表外 `D2`，将省略表名对照用例置于表内 `C2`（隔离表外位置干扰）。

| 输入通道与原文（单元格位置） | 重存后 XML `<f>` | 求值结果 | 验证结论 |
| --- | --- | --- | --- |
| 对象模型 `formula` `=SUM(<src>!Table1[Amount])`（目标 `B2`） | `SUM([1]!Table1[Amount])` | `15` | 真实 Excel 写盘外部工作簿结构化引用固定带 `!` |
| 对象模型 `formula` `=SUM(<src>!Table1[[#Data],[Amount]])`（目标 `B3`） | `SUM([1]!Table1[[#Data],[Amount]])` | `15` | 复合结构化引用外部写盘同样带 `!` |
| 对象模型 `formula` `=SUM(<src>!Table1[[#Headers],[#Data],[Amount]:[Unit Price]])`（目标 `B4`） | `SUM([1]!Table1[[#Headers],[#Data],[Amount]:[Unit Price]])` | `55` | 含列范围与多特殊项说明符的外部表写盘同样带 `!` |
| XML `SUM([1]!Table1[Amount])`（目标 `B2`） | `SUM([1]!Table1[Amount])` | `15` | XML 直读原样保留并正确求值 |
| XML `SUM([1]Table1[Amount])`（目标 `B2`，省略 `!`） | `SUM(#REF!)` | `#REF!` | 即使源工作簿已打开且外部链接有效，Excel 16.115.3 仍退化为 `#REF!`（无修复弹窗） |
| XML `SUM('[1]'!Table1[Amount])`（目标 `B2`） | `SUM([1]!Table1[Amount])` | `15` | 打开期接受单引号包裹 `[1]`，重存剥离引号 |
| XML `SUM([1]Sheet1!Table1[Amount])`（目标 `B2`） | `SUM([1]!Table1[Amount])` | `15` | 打开期接受 `[1]Sheet1!` 前缀，重存规范化为 `[1]!` |
| XML `SUM([1]!Table1[Amount]:[1]!Table1[Unit Price])`（目标 `B2`） | `SUM([1]!Table1[Amount]:[1]!Table1[Unit Price])` | `55` | 外部表结构化引用可作为 `:` 范围运算符两端 |
| XML `SUM(Sheet1!Table1[Amount])` / `SUM(Sheet2!Table1[Amount])`（单工作簿表外 `D2`） | `SUM(Table1[Amount])` | `15` | 表格为工作簿级命名，打开期接受本地单工作表前缀并规范化去除 |
| XML `SUM(Sheet1:Sheet2!Table1[Amount])`（单工作簿表外 `D2`，3D 前缀） | `SUM(Sheet1:Table1[Amount])` | `#NAME?` | 不被识别为 3D 表前缀，被拆分为 `Sheet1` 与 `Table1[Amount]` 的 `:` 范围 |
| XML `SUM([Amount])` / `SUM(Sheet1![Amount])`（单工作簿表内 `C2` 对照） | `SUM(Table1[Amount])` | `15` | 表内单元格允许本地单工作表前缀后省略表名，重存补全表名并剥离表前缀 |
| XML `COUNTA([#Headers])` / `COUNTA(Sheet1![#Headers])`（单工作簿表内 `C2` 对照） | `COUNTA(Table1[#Headers])` | `3` | 表内单元格允许本地单工作表前缀后接 `[#Headers]`，重存补全表名并剥离表前缀 |

注：另基于指向源工作簿的独立合成目标工作簿（未收入上述无弹窗脚本）验证：在外部链接更新提示弹窗选择“不更新”后，`SUM([1]![#Data])` 与 `SUM([1]![1]Table1[Amount])` 无修复弹窗打开，重存分别保持原 XML `<f>` 且求值为 `#REF!`；`SUM([1]Sheet1:Sheet2!Table1[Amount])` 打开时触发 1 次外部链接提示弹窗，重存被拆坏为 `SUM('/var/fold':[1]!Table1[Amount])`（含截断临时目录路径）且求值为 `#NAME?`。

**定义名称中的盘符路径（合成输入，边界输入读取与重存）**。在 XlsxWriter 新建的无外部链接 Part 的工作簿中，向 `xl/workbook.xml` 写入工作簿级名称 `<definedName name="RemoteAmounts">'C:\InspectorFixture\Sales Q1.xlsm'!Sales[Net Amount]</definedName>`。Excel for Mac 16.115.3（16.115.26112915）无修复提示打开，重存保留名称，将其公式改写为 `[1]!Sales[Net Amount]`，并新增 `xl/externalLinks/externalLink1.xml`。目标工作簿为虚构路径，仅核对存储结果，未验证链接解析或求值。

### 6. 未加引号的 Unicode 工作表前缀

**原生写出**。在[计算特性样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/calculation-features.xlsx)副本中将首表改名为 Results，另建 Start_ 和 End_。每次在 End_ 前插入 Temp_，在 Results 的同一行写入 `='Temp_'!A1`、`=SUM('Temp_'!$A1:A$1)`、`=SUM('Temp_:End_'!A1)`、`=SUM('Start_:Temp_'!A1)`，再将 Temp_ 重命名。以下按保存后的工作表 XML 中第一列的 `<f>` 文本分组。重命名失败时另取占位名，不据此推断公式写法。

| 结果 | 测试页签 |
| --- | --- |
| 无引号，如 `<f>金额💰!A1</f>` | `①`、`金额💰`、`हिन्दी`、`école`（小写 e 后接 U+0301）、`AA·BB`、`A—B`、`💰A`、`①A`、`A★B`、`A±B`、`A×B`、`A“B`、`A。B`、`A＿B` |
| 加引号，如 `<f>'A！B'!A1</f>` | `Data set`、`A！B`、`A，B`、`A（B`、`A、B`、A 与 B 之间插入 U+3000 或 U+00A0 |
| 重命名失败（AppleScript） | `A：B`、`A？B`、`A［B`、`A］B`、`A／B`、`A＊B`、`A＼B` |

补测 A 与 B 之间的全角 ASCII 标点（U+FF01–FF0F、FF1A–FF20、FF3B–FF40、FF5B–FF5E），除上述失败项和全角下划线外均加引号，包括全角句点。首字符为全角数字的 `１A` 加引号，`ＡA` 无引号。插入 U+2002、U+2009、U+202F、U+200B、U+200D、`「` 或 `・` 均无引号。仅凭 Unicode 标点或空白类别无法预测写出形式。未穷举其他码点或区域设置。

无引号组的混合绝对引用与三维引用两端也均无引号。[原生精简样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/unicode-sheet-names.xlsx)仅保留两次插表操作（①、金额💰），另在 E1 写入 `=SUM('①:金额💰'!A1)`。对象模型读回 A2 为 `=金额💰!A1`。脱敏后用 Excel 重存，九条 `<f>` 文本均未变化：

| 行 | A | B | C | D | E |
| --- | --- | --- | --- | --- | --- |
| 1 | `①!A1` | `SUM(①!$A1:A$1)` | `SUM(①:End_!A1)` | `SUM(Start_:①!A1)` | `SUM(①:金额💰!A1)` |
| 2 | `金额💰!A1` | `SUM(金额💰!$A1:A$1)` | `SUM(金额💰:End_!A1)` | `SUM(Start_:金额💰!A1)` | 空 |

**边界输入读取与重存**。用 openpyxl 在默认表后按上表无引号组的前 11 项（① 至 A×B）依次建表，各表 A1 写入序号 1 至 11。默认表 A1:A11 逐行直接写入不加引号的跨表引用，B1 写入 `=SUM(①:金额💰!A1)`。Excel 无修复提示，重存保留全部 12 条公式原文，缓存分别为 1 至 11 和 3。含这些字符的外部工作簿前缀未在 Excel 实测。

**定义名称对照**。在矩阵工作簿中用 `make new named item` 创建同名工作簿级常量 `=42`。保存后的 `<definedNames>` 包含上述无引号组的全部 14 项，另有 `A、B`、`A．B`、`A？B`。创建 `Data set`、`A！B`、`A，B`、`A（B` 和含 U+3000、U+00A0 的两项失败。名称创建与页签引号规则存在差异，未据此验证独立表达式中同形字符的解析。

## 未实测范围

- **平台与文件写出**：Windows Excel、Excel for the Web、Strict 命名空间写出未实测；[probe-formula-syntax.py](./probe-formula-syntax.py) 采用 Excel 对象模型内存工作簿完成读数验证，未对 §1–§3 用例逐一执行 `.xlsx` 写盘字节比对（结构化引用及外部表前缀已由 [probe-structured-ref.py](./probe-structured-ref.py) 与 [probe-external-structured-ref.py](./probe-external-structured-ref.py) 完成真实 `.xlsx` 打开重存验证，基础 `<f>` 写出已由 [worksheet/formulas.md](./worksheet/formulas.md) 覆盖）。
- **外部工作簿引用**：`[1]Sheet1!XFD1`、`[1]!Name` 的偏移越界未实测。带工作表名的盘符路径 `'C:\Fixture\[Sales.xlsx]Data'!#REF!` 仅在第三方文件的 `x14:formula1/xm:f` 中观察到，Excel 打开与重存未实测。定义名称中的盘符路径未覆盖其他文件后缀、UNC 或 URL。
- **共享公式畸形 XML 输入**：同表主格 `ref` 重叠尚未实测（主格省略 `ref`、主格非左上角负列偏移、从属格先于主格或落在 `ref` 之外、孤儿/重复 `si` 及偏移越界回绕已在 [worksheet/formulas.md](./worksheet/formulas.md#边界输入读取与重存) 完成真实 `.xlsx` 打开重存验证）。
- **新错误字面量 XML 直读与其余 6 种经典错误**：`<f>` 中直接写入 `#SPILL!` 等 6 种新错误的表现未实测；经典错误字面量中除 `#GETTING_DATA` 与 `#N/A` 外的其余 6 项未逐一实测。
