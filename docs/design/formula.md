# `@ooxml-inspector/formula` 模块设计

本文档定义独立基础包 `@ooxml-inspector/formula`（`packages/formula/`）的架构定位、四层内部结构、词法与文法规格、公开 API 契约及边缘不变量。该包提供零第三方依赖的纯 TypeScript SpreadsheetML 公式词法扫描（`tokenizeFormula`）、只读 AST 解析（`parseFormula`）与无损引用偏移（`shiftFormula`）能力。

- 整体架构与分层原则：[architecture.md](./architecture.md)
- 规范术语表：[CONTEXT.md](../../CONTEXT.md)
- 规范核对与 Excel 实测档案：[formula-syntax.md](../research/xlsx/formula-syntax.md)、[worksheet/formulas.md](../research/xlsx/worksheet/formulas.md)

## 1. 架构定位与职责边界

SpreadsheetML 公式分布在工作表 `<f>`、定义名称 `<definedName>`、条件格式、数据验证、迷你图数据源、表格列公式、透视表计算字段以及 DrawingML 图表数据源（`c:f`）中。公式文本本身独立于 XML 容器与 OPC 关系图，按 [architecture.md](./architecture.md#1-架构与标准分层) 归入**底层基础层**，零运行时依赖，已由 `@ooxml-inspector/xlsx` 单向依赖，后续规划供 `@ooxml-inspector/drawingml` 单向依赖。

```mermaid
flowchart TB
    xlsx["@ooxml-inspector/xlsx"]
    drawingml["@ooxml-inspector/drawingml"]
    formula["@ooxml-inspector/formula (零依赖: Lexer / AST / Shift)"]
    opc["@ooxml-inspector/opc"]
    xml["@ooxml-inspector/xml"]

    xlsx --> formula
    xlsx --> drawingml
    xlsx --> opc
    xlsx --> xml
    drawingml -.->|"规划依赖"| formula
    drawingml --> opc
    drawingml --> xml
    opc --> xml
```

| 负责范围（ECMA-376 Part 1 §18.17 + `[MS-XLSX]` §2.2.2） | 明确不做 |
| --- | --- |
| A1 形式公式的无损词法扫描（`tokenizeFormula`）与只读 AST 解析（`parseFormula`） | 公式求值、重算或类型推导 |
| 完整解析工作表/3D/外部工作簿前缀与表格结构化引用（含转义解码） | 读取工作簿、校验表名/定义名称/外部链接是否存在 |
| 动态数组溢出后缀 `#`、隐式交集前缀 `@` 与 `LAMBDA` 高阶调用 | R1C1 引用语法（XML 存储固定为 A1，见 §18.17.6.1） |
| 基于 AST 与源码区间的无损引用偏移（`shiftFormula`）及越界 `#REF!` 退化 / `'wrap'` 网格回绕 | 数据类型点号字段访问（如 `A1.Population`，当前不纳入） |
| 面向后续静态分析扩展的纯只读、带区间 AST 表达 | 格式化美化（pretty-print）或公式文本规范化改写 |

## 2. 核心设计取舍

### 2.1 零第三方依赖手写 Lexer + Pratt 解析器

- **放弃 ANTLR4 / Chevrotain / Lezer**：ANTLR4 运行时体积与预测机开销高且依赖构建期 codegen；Chevrotain 与 Lezer 引入外部运行时依赖，且无法声明式表达 Excel 的空白交集、坐标/名称上下文消歧与结构化引用嵌套转义。
- **放弃 Peggy**：PEG 不支持左递归，表达后缀 `#`/`%`、高阶调用与空白交集需改写产生式并额外维护 codegen 与 TS 类型桥接。
- **放弃第三方 npm 公式包**：JS/TS 生态中 MIT 许可、纯解析不绑求值且支持现代 Excel 语法的独立包普遍低 star 或停更多年，不适合作为基础依赖。
- **手写可控性**：Excel 公式表达式文法不足 20 条规则，零运行时依赖的纯 TS 手写实现可将错误区间精确到 UTF-16 偏移并按需裁剪特性，风格与 [xml.md](./xml.md) 一致。

### 2.2 AST 消歧与 Span 切片无损重写分离

`shiftFormula` 先经 AST 确定需要偏移的语义节点，再按节点 `[start, end)` 对原串做局部切片替换（Span Patching）：

- 仅靠扁平词法无法准确区分空格交集与普通空白、`1:3` 行引用与数字 `1`、`A:C` 列引用与名称 `A`、`Sheet2!A1:B2` 与 `Sheet2!A1:Sheet2!B2`。
- 重打 AST 会抹去原公式的空白、冗余括号与函数名大小写；Span Patching 保证非引用片段逐字符原样保留。

### 2.3 范围统一为 `BinaryExpr(':')` 并用 `ScopedRef` 包裹前缀

- `:` 在 AST 中统一表示为 `BinaryExpr { op: ':', left, right }`，不折叠出独立的 `RangeRef` 节点，避免静态区域（`A1:B2`）与动态区域（`A1:INDEX(B:B,1)`）、链式区域（`A1:B1:C1`）并存两套表示。静态矩形区域在变换层由 `BinaryExpr(':')` 两侧原子类型直接判定。
- 工作表/3D/外部工作簿前缀通过 `ScopedRef { prefix, target }` 包裹其作用域：
  - `Sheet2!A1` → `ScopedRef(Sheet2, CellRef(A1))`
  - `Sheet2!A1:B2` → `ScopedRef(Sheet2, BinaryExpr(':', CellRef(A1), CellRef(B2)))`
  - `Sheet2!A1:Sheet2!B2` → `BinaryExpr(':', ScopedRef(Sheet2, CellRef(A1)), ScopedRef(Sheet2, CellRef(B2)))`
  - `Sheet2!A1:INDEX(B:B,1)` → `BinaryExpr(':', ScopedRef(Sheet2, CellRef(A1)), CallExpr(INDEX, ...))`
- 该建模与 [formula-syntax.md](../research/xlsx/formula-syntax.md#3-引用偏移与越界退化) 实测一致：`Sheet2!A1:B2` 越界坍缩为 `Sheet2!#REF!`，`Sheet2!A1:Sheet2!B2` 与 `Sheet2!A1:INDEX(...)` 仅替换越界端点并保留 `:`。

### 2.4 刻意偏离 ECMA-376 §18.17.2.2 的规则

以下三处以真实 Excel 实测（[formula-syntax.md](../research/xlsx/formula-syntax.md#1-运算符优先级与一元后缀运算符)）为准：

1. **空格交集优先级高于 `,` 联合**：ECMA-376 §18.17.2.2 表格将 `,` 排在空格之前；实测 `AREAS((A1:B1,C1:D1 D1:E1)) = 2`、`SUM = 7`，实际按 `:` > 空格 > `,` 结合。
2. **接受一元 `+` 与连续一元 `+/-`**：ECMA-376 §18.17.2.2 仅列出一元 `-`；实测 `+A1`、`--5`、`+-5` 与数组常量内 `+2` 均合法。
3. **支持连续后缀 `%`、溢出 `#`、隐式交集 `@` 与高阶调用**：如 `10%%`、`C5#:D5`、`@A1:E1`、`LAMBDA(x,x+1)(5)`。

### 2.5 严格不含前导 `=`

OOXML `<f>` 与 `<definedName>` 均不存储前导 `=`。若传入带 `=` 的字符串，`tokenizeFormula("=A1")` 将首字符 `=` 扫为 `operator`，`parseFormula("=A1")` 与 `shiftFormula("=A1", ...)` 立即抛出 `FormulaError('UNEXPECTED_TOKEN')`。调用方持有带 `=` 的界面公式文本时，须在调用前显式剥离。

## 3. 内部四层架构

包内部按严格单向依赖分为四层，下层对上层零感知，每层可独立单测：

```mermaid
flowchart BT
    Primitives["基础原语层 (A1 坐标原语 / 网格上限 / 常量表 / FormulaError)"]
    Lexer["词法层 (无损词法流 / 工作表前缀 / 结构化引用)"]
    Parser["语法树层 (递归下降 + Pratt / 上下文消歧 / 只读 AST)"]
    Transforms["变换层 (shiftFormula / 按需扩展静态分析)"]

    Lexer --> Primitives
    Parser --> Lexer
    Transforms --> Parser
```

| 层级 | 职责 | 明确边界 |
| --- | --- | --- |
| **基础原语层** | `FormulaError`、`TextRange`；A1 单格/列/行解析、格式化、`$` 拆分与偏移越界计算；错误字面量表、合法名称字符判定 | 无状态纯函数，不扫描完整公式 |
| **词法层** | 单遍线性扫描产出 `FormulaToken[]`（保留 `whitespace` 保证无损拼接）；将**表/3D/外部工作簿前缀**与**结构化引用**拆为独立子解析器 | 纯词法切分，不依赖 `maxRow`/`maxCol`，不做上下文消歧（不产出语义级 `cellRef`/`rowRef`/`colRef`） |
| **语法树层** | 递归下降 + Pratt 优先级解析，产出纯只读、无循环父指针、全节点带 `TextRange` 的 AST；集中完成全部上下文消歧、网格边界与数组矩形校验 | 不改写文本，不依赖工作簿上下文 |
| **变换层** | 纯函数消费只读 AST：基于 Span Patching 的无损引用偏移（`shiftFormula`） | 零侵入下层；静态引用提取等分析能力按需在本层增量扩展 |

## 4. 词法与文法规格

### 4.1 运算符优先级与 Pratt 结合力表

从低到高共 12 级（同级二元运算符均左结合）：

| 优先级 | 类别 | 运算符 | 结合性 | Pratt 结合力 (`lbp` / `rbp`) | 说明 |
| --- | --- | --- | --- | --- | --- |
| 1（最低） | 比较 | `=` `<>` `<` `<=` `>` `>=` | 左结合 | `10` / `11` | |
| 2 | 文本拼接 | `&` | 左结合 | `20` / `21` | |
| 3 | 加减 | `+` `-` | 左结合 | `30` / `31` | |
| 4 | 乘除 | `*` `/` | 左结合 | `40` / `41` | |
| 5 | 幂运算 | `^` | 左结合 | `50` / `51` | 左结合遵循 §18.17.2.2（`2^3^2 = (2^3)^2`） |
| 6 | 一元算术前缀 | `+` `-` | 前缀 | — / `60` | 高于 `^`（`-2^2 = (-2)^2`），同时允许 `2^-3 = 2^(-3)` |
| 7 | 百分号后缀 | `%` | 后缀 | `70` / — | 高于一元 `-`（`-10%^2 = (-(10%))^2`），允许连续 `10%%` |
| 8 | 引用联合 | `,` | 左结合 | `80` / `81` | **仅在非函数参数列表的括号或顶层引用上下文生效** |
| 9 | 隐式交集前缀 | `@` | 前缀 | — / `85` | 低于 `:` 与空格（`@A1:A10 = @(A1:A10)`），高于 `,` 与算术运算符 |
| 10 | 引用交集 | `whitespace` | 左结合 | `90` / `91` | 高于 `,` 联合；连续空白合并为单个交集运算符 |
| 11 | 引用范围 | `:` | 左结合 | `100` / `101` | 允许链式 `A1:B1:C1` 与动态端点 `A1:INDEX(...)` |
| 12（最高） | 后缀溢出与调用 | `#`、紧邻 `(...)` | 后缀 | `110` / — | `A1#:B5 = (A1#):B5`；紧邻无空白 `(` 触发常规或高阶调用 |

### 4.2 核心 EBNF 文法

```ebnf
formula         = expr EOF ;
expr            = (* 按 4.1 Pratt 优先级表解析一元、二元与后缀表达式 *) ;

primary         = number_literal
                | string_literal
                | boolean_literal
                | error_literal
                | array_literal
                | "(" expr ")"
                | scoped_ref
                | structured_ref
                | bare_ref_or_name ;

(* 后缀调用：与 callee 间禁止空白；无二义区分空参 F() 与逗号省略参 F(,) / F(1,) *)
call_suffix     = "(" call_args ;
call_args       = ")"
                | expr ")"
                | [ expr ] "," [ expr ] { "," [ expr ] } ")" ;

(* 数组常量：仅允许常量或带 +/- 前缀的数字常量，且各行长度一致 *)
array_literal   = "{" array_row { ";" array_row } "}" ;
array_row       = array_item { "," array_item } ;
array_item      = [ "+" | "-" ] number_literal
                | string_literal | boolean_literal | error_literal ;

(* 带 '!' 前缀引用：仅当 ':' 右侧为无前缀同构坐标原子时把范围收入同一 ScopedRef *)
scoped_ref      = sheet_prefix ( static_area_target | single_scoped_target ) ;
static_area_target
                = cell_ref ":" cell_ref
                | row_ref  ":" row_ref
                | col_ref  ":" col_ref ;
single_scoped_target
                = cell_ref | name_ref | scoped_table_ref | error_ref (* #REF! *) ;
scoped_table_ref
                = [ table_name ] intra_table_ref ;
                (* 仅限非 3D 前缀且不含内嵌 book_prefix；外部工作簿前缀须显式提供 table_name *)

(* [MS-XLSX] §2.2.2 的 [1]!Sales[Amount] 与带引号的外部路径走 scoped_ref；另兼容无 '!' 形态 [1]Sales[Amount] *)
structured_ref  = [ table_ident ] intra_table_ref ;
table_ident     = [ book_prefix ] table_name ;
intra_table_ref = "[" inner_ref "]"
                | item_keyword
                | "[" [ simple_col_name ] "]" ;
inner_ref       = item_list
                | col_range
                | item_list "," col_range ;
item_list       = item_keyword
                | "[#Headers]" "," "[#Data]"
                | "[#Data]" "," "[#Totals]" ;
item_keyword    = "[#All]" | "[#Data]" | "[#Headers]" | "[#Totals]" | "[#This Row]" ;
col_range       = bracketed_col [ ":" bracketed_col ] ;
bracketed_col   = "[" col_name_chars "]" ;
```

### 4.3 关键消歧规则

1. **函数调用与空白交集的边界**：无论常规调用（`LOG10(100)`、`TRUE()`）还是高阶调用（`LAMBDA(x,x+1)(5)`），仅在 `callee` 紧邻 `(`（中间**零空白**）时触发优先级 12 的后缀 `CallExpr`；一旦 `callee` 与 `(` 之间存在空白（如 `INDEX(A1:C3,0,1) (B1:B3)`），该空白按下方交集规则处理，右侧 `(...)` 解析为 `GroupExpr`。
2. **空白交集判定**：词法层保留全部 `whitespace` token。语法树层仅在「左侧节点属于可求值引用表达式（`CellRef`、`RowRef`、`ColRef`、`NameRef`、`ScopedRef`、`StructuredRef`、`ErrorLiteral('#REF!')`、`CallExpr`、`GroupExpr`、`BinaryExpr(':' | ' ' | ',')`、`UnaryExpr('@')`、`PostfixExpr('#')`），且跳过空白后的下一个 token 能开启引用表达式（非二元运算符、`)`、`}`、`,`、`;`、`EOF`，错误字面量仅接受 `#REF!`）」时，将该段连续空白提升为交集运算符 `' '`；其余位置（如 `SUM( A1 : B1 )`、`A1 + B1`）静默跳过。
3. **逗号角色判定**：解析 `call_args` 时，语法树层关闭逗号联合（`allowUnion = false`，其余算术、比较与引用运算符仍按正常优先级生效）；括号内部 `((A1,B1))` 恢复开启 `,` 作为联合运算符。空括号 `F()` 产出 `args: []`；含 `,` 时的空槽位均产出 `MissingArg`（`F(,)` → 2 项，`F(1,)` → `[1, MissingArg]`）。
4. **纯词法 `ident` / `dollarAtom` / `number` 在语法树层的分类（§18.17.5.1）**：
   - `ident` 紧邻 `(` 时产出 `NameRef` 作为 `CallExpr.callee`（含 `LOG10(...)`、`TRUE()`）；
   - 非调用位置的 `ident`：先尝试成对整列范围提升（`A:C` / `A:$C`；在自定义超大 `maxCol` 下允许 `TRUE:TRUE` / `FALSE:FALSE` 优先于布尔字面量），否则匹配 `TRUE`/`FALSE`（大小写不敏感）为 `BooleanLiteral`；否则若符合 A1 形态且落在 `1..maxCol` × `1..maxRow` 内为 `CellRef`；单字母受限名称 `C`/`R`（大小写不敏感，ECMA-376 §18.17.2.5）在非列范围、非调用位置抛 `INVALID_REFERENCE`；其余标识符按 `NameRef` 解析；
   - `dollarAtom`（含 `$` 的词法原子如 `$A$1`、`$A1`、`A$1`、`$A`、`$1`）：按形态解析为 `CellRef`、`ColRef` 或 `RowRef`，超界或孤立 `$A`/`$1` 未配对 `:` 时抛出 `INVALID_REFERENCE`；
   - `number` / `ident` 提升为 `RowRef` / `ColRef`：仅当 `:` 两侧成对同为纯正整数（或 `$<正整数>`）且 ≤ `maxRow` 时解析为 `BinaryExpr(':', RowRef, RowRef)`；同理仅当 `:` 两侧成对同为纯 ASCII 列字母（或 `$<列字母>`）且 ≤ `maxCol` 时解析为 `BinaryExpr(':', ColRef, ColRef)`。两个成对整行/整列范围可继续以 `:` 连接（如 `1:2:4:5`、`A:B:D:E`），但不会将 3 端点孤立数字/列字母提升为单行/单列引用（`1:3:5`、`A:B:$C` 及受限单字母 `A:B:C`/`A:B:R` 抛 `INVALID_REFERENCE`，合法孤立名称如 `A:B:D` 右端按 `NameRef` 解析，均与 Excel XML 实测一致）。
5. **表前缀与结构化引用边界**：以 `!` 结尾的 `[1]Sheet1!`、`'[1]Sheet 1:Sheet 3'!`、`[1]!` 扫为 `sheetPrefix`；无 `!` 的 `Table1[...]`、`[1]Table1[...]` 与表内省略表名的 `[#Data]` / `[[#This Row],[Col]]` / `[[#Headers],[Col]]` / `[]` 扫为 `structuredRef`，由结构化引用子解析器按 OOXML XML 存储态规则校验并解码单引号转义（`'[`、`']`、`'#`、`''` 与打开期兼容的 `'@`；XML 中 `@` 按字面列名字符处理，当前行固定以 `[#This Row]` 表示）。语法树层允许非 3D 的 `sheetPrefix` 后接不含内嵌工作簿前缀（`spec.workbook === undefined`）的 `structuredRef`，产出 `ScopedRef(prefix, StructuredRef)`；其中本地单工作表前缀允许省略表名（如 `Sheet1![Amount]`、`Sheet1![#Headers]`），外部工作簿前缀（如 `[1]!`、`[1]Sheet1!`）须显式提供表名。3D 前缀、内嵌工作簿前缀或外部工作簿前缀下省略表名（如 `Sheet1:Sheet2!Table1[Col]`、`Sheet1![1]Table1[Col]`、`[1]![1]Table1[Col]`、`[1]![#Data]`）均抛出 `INVALID_REFERENCE`。
   - 未加引号的表名按[Excel 实测](../research/xlsx/formula-syntax.md#6-未加引号的-unicode-工作表前缀)单独探测。本地与 `[1]` 外部前缀、三维两端共用扫描逻辑。保留普通标识符终点，从该处按码点继续读取组合标记、符号、非 ASCII 数字等，区间按 UTF-16 码元累加，不归一化。排除控制字符、孤立代理项、U+00A0、U+3000、顿号、全角 ASCII 标点（全角下划线除外）及开头的全角数字。该规则用于识别前缀，不判定所有页签的命名合法性。
   - 仅在紧跟 `!` 时消费完整候选，否则沿用普通名称、结构化引用与错误处理。定义名称的独立表达式未充分实测，故保持 `isNameStartChar` 与 `isNamePartChar` 不变。本地前一个非空白 token 为表前缀或冒号时不探测三维范围，避免将 `Sheet2!A1:B2:Sheet2!C2` 中的 `B2:Sheet2!` 合并。

6. **带单引号的 Windows 工作簿路径**：依据[外部工作簿重存实测](../research/xlsx/formula-syntax.md#5-外部工作簿与工作表前缀结构化引用)，兼容 XML 中尚未改写为索引的盘符绝对路径。解码 `''` 后，先识别 ASCII 盘符、冒号和反斜杠，再对工作表部分应用原有的单表与 3D 规则。文件名须含非空主名和 `.xls`、`.xlsx`、`.xlsm` 或 `.xlsb` 后缀（忽略大小写）。不探测文件，不归一化路径，不将相对路径、UNC 或 URL 识别为盘符路径。
   - `'C:\InspectorFixture\Sales Q1.xlsm'!Sales[Net Amount]` 与 `[1]!Sales[Net Amount]` 均产出 `ScopedRef`，前者的 `prefix.workbook` 为 `C:\InspectorFixture\Sales Q1.xlsm`，`quoted` 为 `true`，`sheet` 和 `endSheet` 均为 `undefined`。目标仍为 `StructuredRef`，`spec.workbook` 为 `undefined`，沿用外部引用的表名限制。
   - `'C:\Fixture\[Sales.xlsx]Data'!#REF!` 中方括号仅界定文件名，`prefix.workbook` 为 `C:\Fixture\Sales.xlsx`，`sheet` 为 `Data`。两种写法的 `prefixRange` 均覆盖原始引号至 `!`，偏移时保留原文。

## 5. 核心公开 API 契约

### 5.1 错误、位置与词法流

```ts
/** 0-based 半开 UTF-16 字符区间 `[start, end)`。 @public */
export interface TextRange { readonly start: number; readonly end: number; }

/** @public */
export type FormulaErrorCode =
    | 'EMPTY_FORMULA' | 'UNEXPECTED_CHAR' | 'UNTERMINATED_STRING'
    | 'UNTERMINATED_SHEET_PREFIX' | 'UNTERMINATED_STRUCTURED_REF'
    | 'INVALID_SHEET_PREFIX' | 'INVALID_STRUCTURED_REF' | 'INVALID_REFERENCE'
    | 'INVALID_ARRAY_LITERAL' | 'UNEXPECTED_TOKEN' | 'MAX_DEPTH_EXCEEDED';

/** @public */
export class FormulaError extends Error {
    readonly code: FormulaErrorCode;
    readonly range: TextRange;
}

/** 工作表 / 3D / 外部工作簿前缀。 @public */
export interface SheetPrefix {
    readonly workbook: string | undefined; // 外部工作簿标识（如 '1' 对应 [1]）或已解码的 Windows 完整路径
    readonly sheet: string | undefined;    // 已解码 '' -> '；工作簿级前缀时为 undefined
    readonly endSheet: string | undefined; // 3D 结束表名
    readonly quoted: boolean;
}

/** @public */
export type StructuredRefItem = 'All' | 'Data' | 'Headers' | 'Totals' | 'This Row';

/** 解析后的结构化引用结构（`[MS-XLSX]` §2.2.2，OOXML XML 存储态）。 @public */
export interface StructuredRefSpec {
    readonly workbook: string | undefined; // 仅无 '!' 形态如 [1]Sales[Col] 设值；[1]!Table1[Col] 见 ScopedRef.prefix.workbook
    readonly table: string | undefined;    // 表内省略表名时为 undefined
    readonly items: readonly StructuredRefItem[];
    readonly startColumn: string | undefined; // 已解码转义
    readonly endColumn: string | undefined;
}

/** 纯词法 token 类型（不做上下文或网格上限判定）。 @public */
export type FormulaTokenType =
    | 'whitespace' | 'number' | 'string' | 'error'
    | 'ident' | 'dollarAtom' | 'sheetPrefix' | 'structuredRef'
    | 'operator' | 'lparen' | 'rparen' | 'lbrace' | 'rbrace' | 'comma' | 'semicolon';

/** @public */
export interface FormulaToken {
    readonly type: FormulaTokenType;
    readonly raw: string;
    readonly range: TextRange;
}

/** 单遍无损词法扫描（不含前导 `=`）；拼接全部 token.raw 严格等于 source。 @public */
export function tokenizeFormula(source: string): readonly FormulaToken[];
```

### 5.2 只读 AST 与解析入口

所有 AST 节点均为无循环父指针的纯只读对象（安全支持 `JSON.stringify`；超范围数字字面量如 `1e309` 的 `NumberLiteral.value` 为 `Infinity`，JSON 序列化为 `null` 而 `raw` 保留原文），统一携带 `readonly type` 与 `readonly range: TextRange`：

```ts
/** @public */
export type BinaryOperator =
    | ':' | ' ' | ',' | '^' | '*' | '/' | '+' | '-' | '&'
    | '=' | '<>' | '<' | '<=' | '>' | '>=';
/** @public */
export type UnaryOperator = '+' | '-' | '@';
/** @public */
export type PostfixOperator = '%' | '#';

/** @public */
export interface NumberLiteral { readonly type: 'NumberLiteral'; readonly value: number; readonly raw: string; readonly range: TextRange; }
/** @public */
export interface StringLiteral { readonly type: 'StringLiteral'; readonly value: string; readonly raw: string; readonly range: TextRange; }
/** @public */
export interface BooleanLiteral { readonly type: 'BooleanLiteral'; readonly value: boolean; readonly raw: string; readonly range: TextRange; }
/** @public */
export interface ErrorLiteral { readonly type: 'ErrorLiteral'; readonly value: string; readonly range: TextRange; }

/** 数组常量内允许的元素节点（ECMA-376 §18.17.2.1）。 @public */
export type ArrayItemExpr =
    | NumberLiteral | StringLiteral | BooleanLiteral | ErrorLiteral
    | { readonly type: 'UnaryExpr'; readonly op: '+' | '-'; readonly operand: NumberLiteral; readonly range: TextRange };

/** @public */
export type FormulaExpr =
    | NumberLiteral | StringLiteral | BooleanLiteral | ErrorLiteral
    | { readonly type: 'ArrayLiteral'; readonly rows: readonly (readonly ArrayItemExpr[])[]; readonly range: TextRange }
    | { readonly type: 'CellRef'; readonly col: number; readonly row: number; readonly colAbs: boolean; readonly rowAbs: boolean; readonly raw: string; readonly range: TextRange }
    | { readonly type: 'RowRef'; readonly row: number; readonly abs: boolean; readonly raw: string; readonly range: TextRange }
    | { readonly type: 'ColRef'; readonly col: number; readonly abs: boolean; readonly raw: string; readonly range: TextRange }
    | { readonly type: 'NameRef'; readonly name: string; readonly range: TextRange }
    | { readonly type: 'StructuredRef'; readonly spec: StructuredRefSpec; readonly raw: string; readonly range: TextRange }
    | { readonly type: 'ScopedRef'; readonly prefix: SheetPrefix; readonly prefixRange: TextRange; readonly target: FormulaExpr; readonly range: TextRange }
    | { readonly type: 'UnaryExpr'; readonly op: UnaryOperator; readonly operand: FormulaExpr; readonly range: TextRange }
    | { readonly type: 'PostfixExpr'; readonly op: PostfixOperator; readonly operand: FormulaExpr; readonly range: TextRange }
    | { readonly type: 'BinaryExpr'; readonly op: BinaryOperator; readonly left: FormulaExpr; readonly right: FormulaExpr; readonly range: TextRange }
    | { readonly type: 'CallExpr'; readonly callee: FormulaExpr; readonly args: readonly FormulaExpr[]; readonly range: TextRange }
    | { readonly type: 'MissingArg'; readonly range: TextRange }
    | { readonly type: 'GroupExpr'; readonly expr: FormulaExpr; readonly range: TextRange };

/** @public */
export interface ParseFormulaOptions {
    readonly maxRow?: number;   // 默认 1048576
    readonly maxCol?: number;   // 默认 16384 (XFD)
    readonly maxDepth?: number; // 默认 256
}

/**
 * 解析不含前导 `=` 的 A1 公式为只读 AST；`maxRow` / `maxCol` / `maxDepth` 为非正安全整数时抛 `RangeError`。
 * @public
 */
export function parseFormula(source: string, options?: ParseFormulaOptions): FormulaExpr;
```

### 5.3 无损引用偏移

```ts
/** 偏移越界策略：`'ref'` 坍缩为 `#REF!`，`'wrap'` 按网格取模回绕。 @public */
export type ShiftOverflowMode = 'ref' | 'wrap';

/** `shiftFormula` 可选配置项（独立扩展点，继承 `ParseFormulaOptions`）。 @public */
export interface ShiftFormulaOptions extends ParseFormulaOptions {
    /** 越界处理策略：默认 `'ref'`（对齐 Excel 复制公式）；`'wrap'` 对齐 Excel XML 共享公式加载回绕行为。 */
    readonly overflow?: ShiftOverflowMode;
}

/**
 * 按安全整数 `(rowOffset, colOffset)` 无损偏移相对引用（非安全整数抛 `RangeError`）。
 * `(0, 0)` 完成解析校验后原样返回 `source`；非零偏移仅替换坐标发生变动或越界的区间（改写坐标输出大写列字母并保留 `$`，未变动引用保留原文）。
 * @public
 */
export function shiftFormula(
    source: string,
    rowOffset: number,
    colOffset: number,
    options?: ShiftFormulaOptions,
): string;
```

## 6. 硬不变量与边缘边界

1. **词法无损拼接不变量**：对任意合法词法输入 `source`，`tokenizeFormula(source).map((t) => t.raw).join('') === source`，且相邻 token 的 `range` 首尾连续覆盖 `[0, source.length)`。
2. **`shiftFormula` 越界处理规则**（对齐 [formula-syntax.md](../research/xlsx/formula-syntax.md#3-引用偏移与越界退化) 与 [worksheet/formulas.md](../research/xlsx/worksheet/formulas.md#1-合法边界输入无修复弹窗) 实测）：
   - **默认 `'ref'`（复制公式语义）**：
     - **单格 / 单行 / 单列**：非 `$` 锁定维偏移后若 `< 1` 或超出 `maxRow`/`maxCol`，替换为 `#REF!`；否则若坐标发生变动则格式化为大写列字母 + 行号并保留 `$`，未变动引用原样保留。
     - **静态区域**（`BinaryExpr(':')` 的 `left`、`right` 同为裸 `CellRef`、`RowRef` 或 `ColRef`）：任一端点越界时，将整个 `BinaryExpr(':')` 区间坍缩为单个 `#REF!`。
     - **跨表 / 3D 前缀**（`ScopedRef`）：只替换 `target.range`，保留 `prefixRange` 原文：`Sheet2!XFD1048576` 与 `Sheet2!A1:B2` 越界均产出 `Sheet2!#REF!`，`Sheet1:Sheet2!A1` 产出 `Sheet1:Sheet2!#REF!`。
     - **非静态区域与双前缀范围**：`A1:INDEX(B:B,1)`、`A1:B2:C2`、`Sheet2!A1:Sheet2!B2` 的外层 `:` 各自独立偏移左右子树并保留 `:`（产出 `#REF!:INDEX(B:B,1)`、`#REF!:C1`、`Sheet2!#REF!:Sheet2!B1`）。
   - **可选 `'wrap'`（XML 共享公式加载语义）**：
     - 非 `$` 锁定维按 `maxRow` / `maxCol` 取模回绕至 `1..maxRow` / `1..maxCol`，不产生 `#REF!`；静态区域两端各自独立回绕且不重排端点（如 `SUM(A1048575:A1048576)` 下移 1 行得 `SUM(A1048576:A1)`，`A1` 左移 1 列得 `XFD1`）。
   - **溢出后缀 `#`**：`PostfixExpr('#', operand)` 仅替换 `operand` 并保留 `#`（`A1#` 下移为 `A2#`；`'ref'` 模式下上移越界为 `#REF!#`，`'wrap'` 模式下回绕为 `A1048576#`）。
   - **不可偏移项**：`NameRef`、`StructuredRef`、`StringLiteral`、`ErrorLiteral` 与常规函数名 `CallExpr.callee`（`NameRef` 及带前缀的 `ScopedRef(NameRef)`）永不改写；高阶调用表达式 `callee`（如 `LAMBDA(x, a1+x)(b1)`）内部相对引用正常偏移。
3. **数组常量约束**：禁止嵌套 `{...}`、引用/调用元素与不等行宽，违规抛 `FormulaError('INVALID_ARRAY_LITERAL')`。
4. **错误字面量识别边界**：经典 8 种（`#DIV/0!`、`#N/A`、`#NAME?`、`#NULL!`、`#NUM!`、`#REF!`、`#VALUE!`、`#GETTING_DATA`）与 6 种现代错误（`#SPILL!`、`#CALC!`、`#FIELD!`、`#CONNECT!`、`#BLOCKED!`、`#UNKNOWN!`）在词法层均按大小写不敏感匹配为 `error` token 并保留原文。
5. **嵌套深度与线性扫描**：`parseFormula` 超过 `maxDepth`（默认 `256`）抛出 `MAX_DEPTH_EXCEEDED`；词法层全程单遍无回溯扫描，避免正则 ReDoS。
6. **空公式与尾随 token**：`parseFormula` 对空串或纯空白抛出 `EMPTY_FORMULA`（`tokenizeFormula` 对空串返回空数组，对纯空白返回单个 `whitespace` token）；顶层表达式解析结束后未抵达 `EOF` 抛出 `UNEXPECTED_TOKEN`。

## 7. 内部模块与单测目录划分

包根目录为 `packages/formula/`（零 `dependencies`，纯 ESM，提供中英双语 README）。源码按四层职责分目录隔离，依赖严格单向（`primitives` ← `lexer` ← `parser` ← `transforms`），`tests/unit/` 与 `src/` 一一镜像，`tests/integration/` 经公开入口做端到端回归：

```text
packages/formula/
├── src/
│   ├── primitives/                 # 基础原语层（无内部依赖）
│   │   ├── errors.ts               # FormulaError、FormulaErrorCode、TextRange
│   │   ├── constants.ts            # 错误字面量表、运算符优先级常量、名称字符判定
│   │   ├── ref-atoms.ts            # A1/行/列原子解析、格式化、$ 拆分与偏移越界计算
│   │   └── index.ts
│   ├── lexer/                      # 词法层（仅依赖 primitives）
│   │   ├── sheet-prefix.ts         # 工作表 / 3D / 外部工作簿前缀解析与 '' 转义解码
│   │   ├── structured-ref.ts       # 结构化引用微观解析（含外部 [book] 与单引号转义）
│   │   ├── tokenizer.ts            # 无损线性词法扫描器（tokenizeFormula）
│   │   └── index.ts
│   ├── parser/                     # 语法树层（仅依赖 primitives、lexer）
│   │   ├── ast.ts                  # FormulaExpr、ArrayItemExpr 只读 AST 类型定义
│   │   ├── parser.ts               # 递归下降 + Pratt 解析器与上下文消歧（parseFormula）
│   │   └── index.ts
│   ├── transforms/                 # 变换层（仅依赖 primitives、parser）
│   │   ├── shift.ts                # 基于 AST + Span Patching 的无损偏移（shiftFormula）
│   │   └── index.ts
│   └── index.ts                    # 最小公开导出面（全部标注 @public）
└── tests/
    ├── unit/
    │   ├── primitives/             # ref-atoms.test.ts、constants.test.ts
    │   ├── lexer/                  # sheet-prefix.test.ts、structured-ref.test.ts、tokenizer.test.ts
    │   ├── parser/                 # precedence.test.ts、references.test.ts、literals-calls.test.ts、errors.test.ts
    │   └── transforms/             # shift.test.ts
    └── integration/
        └── public-api.test.ts      # 公开入口端到端回归
```

## 8. 关联索引

- 整体架构与包分层：[architecture.md](./architecture.md)
- 同级基础包设计参考：[xml.md](./xml.md)、[opc.md](./opc.md)
- 公式文法与偏移调研档案：[formula-syntax.md](../research/xlsx/formula-syntax.md)
- 工作表 `<f>` / `<v>` 调研档案：[worksheet/formulas.md](../research/xlsx/worksheet/formulas.md)
