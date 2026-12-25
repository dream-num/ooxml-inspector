# 段落、文本片段与行内内容（`w:p`、`w:r`）

段落属性和文本片段属性各自只能出现在相应内容之前。直接格式中省略加粗、显式开启、显式关闭有不同语义，Word 重存时是否保留直接格式还受默认段落样式影响。Strict 与 Transitional 都允许部分长度类型使用带单位的数值，开关词法则只有 Transitional 接受 `on`、`off`。

## 规范

### 段落与文本片段（Run）的内容模型

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §17.3.1.22、§17.3.1.26、§17.3.2.25、§17.3.2.28 及 Part 1、Part 4 附录 A.1 定义以下顺序。两套命名空间见[主文档](document.md#包入口与命名空间)。

| 类型 | 开头的属性容器 | 此后的内容 |
| --- | --- | --- |
| `CT_P` | `w:pPr`（`0..1`） | `EG_PContent`（`0..*`），可选 `EG_ContentRunContent`、`w:fldSimple`、`w:hyperlink`、`w:subDoc` 等分支 |
| `CT_R` | `EG_RPr`（`0..1`），内含可选的 `w:rPr` | `EG_RunInnerContent`（`0..*`），文本、制表、换行、域字符、绘图等可按文档顺序交错或重复 |

`EG_ContentRunContent` 包含 `w:r`、`w:sdt`、`w:customXml`、`w:smartTag`、`w:dir`、`w:bdo` 和文本片段级标记等。空段落、空文本片段均满足 XSD。普通 `w:t` 位于文本片段内，书签边界可与文本片段同级。

### 段落与文本片段属性

依据 Part 1 §17.3.1.12–13、§17.3.1.19–20、§17.3.1.24、§17.3.1.26、§17.3.1.29、§17.3.1.31、§17.3.1.33、§17.3.1.37–38，Part 4 §14.2.1.2、§14.10.2、§14.10.6 与两套附录 A.1：

- `CT_PPr` 在 `CT_PPrBase` 的可选单次元素序列之后依次允许一个 `rPr`、一个 `sectPr` 和一个 `pPrChange`，三者均可省略。基础序列中 `numPr` 先于 `pBdr`，再依次为 `shd`、`tabs`、`spacing`、`ind`、`jc` 和 `outlineLvl`，其间另有其他可选属性。`numPr` 内可选的 `ilvl` 在 `numId` 前。**正文与 XSD 的差异**：§17.3.1.20 给出大纲级别 0–9，XSD 使用未限范围的 `CT_DecimalNumber`。
- `CT_PBdr` 依次允许 `top`、`left`、`bottom`、`right`、`between`、`bar` 各一次。`CT_Border` 必填 `val`（`ST_Border`），线型边框的 `sz` 以八分之一磅计，`space` 以磅计。`CT_Tabs` 至少含一个 `tab`，必填 `val` 和有符号 `pos`，`leader` 可选。
- `spacing` 的 `before`、`after` 为无符号长度，`line` 为有符号类型，`lineRule` 允许 `auto`、`atLeast`、`exact`。缩进的 `start`、`end` 为有符号长度，`hanging`、`firstLine` 为无符号长度。正文规定两者并存时忽略 `firstLine`，XSD 将两者分别列为可选。`ind` 的 `left`、`right` 属性及 `ST_Jc`、`ST_TabJc` 的同名枚举仅限 Transitional。

依据 Part 1 §17.3.1.29、§17.3.2.6、§17.3.2.15、§17.3.2.26、§17.3.2.28、§17.3.2.32、§17.3.2.35、§17.3.2.40、§17.3.2.42 与两套附录 A.1：

- **正文与 XSD 的差异**：`CT_RPr` 和 `CT_ParaRPr` 均以可重复的 `EG_RPrBase` 选择组容纳基础属性，顺序不限，可选的 `rPrChange` 位于末尾。§17.3.1.29、§17.3.2.28 明确每个子元素不得重复，并注明 XSD 未体现此限制。
- `rFonts` 的 `hint` 允许 `default`、`eastAsia`、`cs`。字符间距为有符号长度。`color` 必填 `val`（`ST_HexColor`），`u` 的 `val`（`ST_Underline`）可选。`shd` 必填 `val`（`ST_Shd`），图案颜色与填充各有独立的可选主题色、色调和明暗属性。`highlight` 与 `vertAlign` 必填对应枚举值。

### 开关与样式

Part 1 §17.3.2.1、§17.7.3、§22.9.2.7，附录 A.1、A.6.9 及 Part 4 附录 A.1、A.7.9 将开关值和元素出现与否分开定义。`CT_OnOff` 的 `w:val` 可选，`ST_OnOff` 本身只有真、假两种值。以非复杂文字的直接加粗为例：

| 直接格式 | 语义 |
| --- | --- |
| 省略 `w:b` | 保留样式层级给出的格式，整个层级均未设置时不加粗 |
| `<w:b/>` | 元素存在、属性省略，正文规定为真 |
| 显式 `w:val="1"` 或 `"true"` | 开启 |
| 显式 `w:val="0"` 或 `"false"` | 关闭，即使样式已加粗 |

Strict 使用 `xsd:boolean` 的上述四个词法。Transitional 的联合类型另含字符串枚举 `on`、`off`，分别为真和假。空字符串不等于省略属性。`w:b` 属于切换属性，直接格式显式值优先。在样式内，§17.7.3 规定先沿同层的 `basedOn` 链取首个声明，再合并各层。文档默认值为真时有效值为真，否则对各层有效值做异或。

### 数值、单位与词法

下表依据 Part 1 §17.18.10、§17.18.23、§17.18.42、§17.18.81、§22.9.2.12、§22.9.2.14–§22.9.2.16 及 Part 1 附录 A.1、A.6.9 与 Part 4 附录 A.1、A.7.9。五种类型的联合分支或基类型在两套 XSD 中一致。

| 类型 | 无后缀分支 | 带单位分支 | 示例 |
| --- | --- | --- | --- |
| `ST_TwipsMeasure` | `ST_UnsignedDecimalNumber`，每单位 1/20 磅 | `ST_PositiveUniversalMeasure` | `720` 与 `0.5in` 均为 36 磅 |
| `ST_SignedTwipsMeasure` | `xsd:integer`，每单位 1/20 磅 | `ST_UniversalMeasure` | `-720` 与 `-12.7mm` 均为 −36 磅 |
| `ST_HpsMeasure` | `ST_UnsignedDecimalNumber`，每单位 1/2 磅 | `ST_PositiveUniversalMeasure` | `w:sz/@w:val` 的 `24` 与 `12pt` 均为 12 磅（§17.3.2.38） |
| `ST_EighthPointMeasure` | `ST_UnsignedDecimalNumber`，每单位 1/8 磅 | 无 | `24` 为 3 磅 |
| `ST_DecimalNumber` | `xsd:integer`，含义由使用位置决定 | 无 | 书签编号 `7` |

- 整数分支使用十进制整数词法，可有符号和前导零，不接受小数点或指数。`xsd:integer` 未限定为 32 位。`ST_UnsignedDecimalNumber` 基于 `xsd:unsignedLong`，值域为 `0..18446744073709551615`。
- `ST_UniversalMeasure` 的模式为 `-?[0-9]+(\.[0-9]+)?(mm|cm|in|pt|pc|pi)`。`ST_PositiveUniversalMeasure` 去掉开头的可选负号。数值与小写单位紧邻，`1in = 72pt = 2.54cm`，`1pc = 1pi = 12pt`。规范允许读写间改变单位。
- **正文与 XSD 的差异**：多处正文使用“正数”，但无符号整数和不带负号的单位模式均允许零。§17.18.81 的分项文字称带单位分支为正小数，同条示例却给出 `-12.7mm`，其联合类型和 XSD 也允许负号。具体属性可有额外限制。

### 文本与特殊字符

依据 Part 1 §17.3.3.1、§17.3.3.4、§17.3.3.18、§17.3.3.29–§17.3.3.32、§17.18.3–§17.18.4、§17.18.79：

- `w:t` 的 `CT_Text` 扩展字符串类型，可选 `xml:space`。按 [XML 1.0 §2.10](https://www.w3.org/TR/xml/#sec-white-space)，`preserve` 表明应保留空白，`default` 恢复应用默认处理。省略时沿用作用域内的设置。规范未给出统一的首尾空格裁剪算法。
- 文本片段内的 `<w:tab/>` 前进至下一个制表位。`<w:br/>` 的可选 `w:type` 为 `textWrapping`（省略时）、`page` 或 `column`。可选 `w:clear` 为 `none`（省略时）、`left`、`right` 或 `all`，控制绕排浮动对象时的续排位置，仅对 `textWrapping` 生效。`<w:cr/>` 的换行行为等同于两属性都省略的 `w:br`。
- `<w:noBreakHyphen/>` 表示不允许在此断行的连字符，`<w:softHyphen/>` 表示可选断字点，仅在此断行时显示连字符。
- `w:sym` 用自身的 `w:font` 与 `w:char` 选取符号。XSD 中两属性均可选，前者为字符串，后者为 `ST_ShortHexNumber`（两字节、四位十六进制）。正文允许直接字符值或加上十六进制 `F000` 的私用区写法，未说明缺失属性时的完整字形选择规则。

### 超链接、书签与域

- **超链接**（Part 1 §17.16.22）中 `EG_PContent` 为 `0..*`。`r:id`（`ST_RelationshipId`）引用所属 Part 的关系，优先于当前文档书签名 `w:anchor`。没有关系目标时，省略锚点或找不到书签会指向文档开头。`w:tooltip` 是可选提示字符串。以上属性均可省略，另有可选的 `w:tgtFrame`、`w:docLocation`、`w:history`。
- **书签**（§17.13.6.1–§17.13.6.2）以 `w:bookmarkStart` 和随后的 `w:bookmarkEnd` 标出可跨段的范围。两端必填同值的 `w:id`（`ST_DecimalNumber`），起点还必填字符串 `w:name`。缺少对应端点违反正文配对要求。
- **简单域**（§17.16.19）的 `w:fldSimple` 必填字符串 `w:instr`，子内容 `EG_PContent`（`0..*`）表示当前结果。Transitional 还可在结果之前放一个 `w:fldData`。
- **复杂域**（§17.16.18、§17.16.23、§17.18.29）用文本片段内的 `w:fldChar` 标界，必填 `w:fldCharType`。依次是 `begin`、域代码（`w:instrText`，同为 `CT_Text`）、可选的 `separate` 和结果、`end`。无分隔符表示无结果。允许嵌套，至所在正文流结束仍未闭合时不生成该域，结果按普通文本处理。代码区外的 `w:instrText` 按普通文本处理。§17.16.18 示例解说中的 `start` 与示例 XML、枚举及 XSD 的 `begin` 不一致。
- 两种域的 `w:fldLock`、`w:dirty` 均可选，§17.16.18–§17.16.19 规定省略时默认均为假；在复杂域中，这两个属性若出现在非 `begin` 的 `w:fldChar` 上可被忽略。`w:fldChar` 在 Strict 下可含一个 `w:ffData`，Transitional 还可选择 `w:fldData` 或 `w:numberingChange`，三者至多取一。

## Word for Mac 16.118.1（16.118.26121929，系统语言 zh-Hans-CN）实测

### 原生写出

采用[最小包与重存操作](document.md#原生写出)，把正文换成各组段落并在末尾加 `<w:sectPr/>`。除注明外均为 Transitional 合成输入，均在 18 秒打开轮询期内取得可写副本并完成重存。单段输入读到 1 段。脚本未监测弹窗，重存结果不说明界面是否提示修复。

- **混合文本片段**。一个段落、一个 `w:r` 内依次写入 `<w:t>A</w:t><w:tab/><w:br/><w:cr/><w:noBreakHyphen/><w:softHyphen/><w:sym w:font="Symbol" w:char="F061"/><w:t>B</w:t>`。重存拆成八个文本片段，每个文本片段只含原序列中的一个子元素，顺序、符号字体和编码不变，`w:cr` 与 `w:br` 分别保留。
- **书签、超链接与域**。单段内用编号 `7`、名称 `Here` 的书签包围文字 A，随后是仅设 `w:anchor="Here" w:tooltip="Tip"` 的超链接（文字 B）和 `<w:fldSimple w:instr=" PAGE ">`（结果 1）。三处文字分别用一个文本片段。重存书签两端编号均变为 `0`，名称不变。链接和简单域分别改写为含 `begin`、`separate`、`end` 的复杂域，结果仍为 B 和 1。前者指令为 `HYPERLINK \l "Here" \o "Tip" \h`，后者写成 `<w:instrText xml:space="preserve"> PAGE </w:instrText>`。

### 边界输入读取与重存

**空格**。六段各含一个文本片段，其中只有一个 `w:t`，每对依次省略和显式设置 `xml:space="preserve"`。读到 6 段。下表用 `␠` 表示一个 U+0020。

| 文本输入 | 省略属性后的重存 | 显式保留后的重存 |
| --- | --- | --- |
| `␠A␠␠B␠` | `A␠␠B`，未补属性 | 原样保留文本和属性 |
| `A␠␠B` | 原样，无属性 | 文本不变，移除属性 |
| `␠` | 空段落，无文本片段 | 保留一个空格和属性 |

**直接加粗与样式**。八段各含一个文本片段，文字均为 B。依次省略文本片段属性、写 `<w:b/>`、写 `w:b` 的 `w:val` 为 `0`、`1`、`true`、`false`、`on`、`off`。第二份仅增加样式 Part 及相应关系和内容类型，唯一样式为默认段落样式（`w:styleId="Normal"`、名称 `Normal`、`w:default="1"`），其中 `<w:rPr><w:b/></w:rPr>`。两份均读到 8 段，第二份重存后默认样式仍声明加粗。

| 文本片段输入 | 无样式 Part 时写回的直接格式 | 默认段落样式加粗时写回的直接格式 |
| --- | --- | --- |
| 省略 | 无 | 无 |
| 空元素、`1`、`true`、`on` | `<w:b/>` | 无 |
| `0`、`false`、`off` | 无 | `<w:b w:val="0"/>` |

Strict 对照采用相应命名空间、关系及 `w:conformance="strict"`，无样式 Part，取前六段。读到 6 段，重存保留 Strict，直接格式与表中无样式组的前六段一致。

**字号与异常词法**。一个段落中只有一个文本片段，文字为 A，文本片段属性仅写 `w:sz`。分别输入 `w:val="24"`、`w:val="12pt"`，Strict 和 Transitional 四份均写回 `24`。Transitional 另测 `4000`，仍写回 `4000`，该数值在 XSD 无符号整数范围内。另取无样式的单段 B，仅写 `<w:b w:val="maybe"/>`，重存得到 `<w:b/>`。

**需维护者确认的边界**：`maybe` 不在任一套 XSD 中。此处只观察到这一非法值的改写，无法推定任意未知值或实际显示结果。显式关闭是否保留也只在上述两种样式环境中比对。

## 未实测范围

段落属性顺序、重复片段属性、边框、制表位、缩进和大纲级别越界的 Word 行为未实测，这些规则仅核对规范，未运行桌面 Office。界面修复提示、实际字号、符号字形、断行排版、域更新和链接跳转未实测。外部关系、跨段书签、嵌套与未闭合域、复杂样式继承、其他非法值、整数极限、单位换算舍入和 Strict 的其余组合未实测。Windows 版及网页版 Word 未实测。
