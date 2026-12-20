# 绘图文本的字符格式

Excel for Mac 会分别写出文字填充、字符轮廓、高亮和下划线填充。大小写和字高设置保留原文。字符方向与智能标记有两处默认值冲突，重存结果也无法单独确定全部省略语义。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.1.2.3.2、§21.1.2.3.9 和 §21.1.2.2.3 的 `a:defRPr`、`a:rPr` 和 `a:endParaRPr` 共用 `CT_TextCharacterProperties`。以下约束来自正文与 Part 1、Part 4 附录 A.4.1 的 `dml-main.xsd`。下表属性均可省略。

| 属性 | 正文与 XSD |
| --- | --- |
| `cap` | §20.1.10.63 的 `ST_TextCapsType` 基于 `xsd:token`，限定为 `none`、`small`、`all`。仅影响显示 |
| `kumimoji`、`normalizeH` | 布尔值。分别控制竖排中的数字方向和字符等高。正文规定省略时为假 |
| `noProof`、`dirty`、`err` | 校对相关布尔值。XSD 未给 `noProof` 指定默认值，后两项分别默认为真、假 |
| `smtClean`、`smtId` | 智能标记检查状态与标识符。前者为布尔值，默认值存在分歧。后者为 `xsd:unsignedInt`，值域 0 至 4294967295，XSD 默认为 0 |
| `bmk` | 书签链接目标名，类型为 `xsd:string` |

子元素按轮廓、填充、效果、高亮、下划线线条、下划线填充、[字体](text-fonts.md)、超链接、字符方向、扩展列表排列。各组可省略。以下元素或选择组各至多一次。

- 填充与高亮之间的 `EG_EffectProperties` 在两版 XSD 中均可省略，出现时在 `effectLst` 与 `effectDag` 中二选一。`CT_EffectList` 允许空列表，[效果子元素顺序](outer-shadow.md#规范)与形状相同。
- `ln`（§20.1.2.2.24）与 `uLn` 共用 `CT_LineProperties`，线宽 `w` 的整数单位为 EMU。`highlight`（§21.1.2.3.4）使用 `CT_Color`，必须含一个颜色元素。
- §21.1.2.3.12–15 将下划线的线条和填充分为两组独立选择。`uLnTx` 与 `uLn` 互斥，`uFillTx` 与 `uFill` 互斥。两个跟随文字的元素内容为空。`uFill` 必须含一个 `EG_FillProperties` 成员，包括显式的 `noFill`。
- 字符方向 `a:rtl`（§21.1.2.2.8）只有可选属性 `val`。按 §22.9.2.7 和 `shared-commonSimpleTypes.xsd`，Strict 的 `ST_OnOff` 接受 XML 布尔值，Transitional 还接受字符串 `on` 和 `off`。

### 字符效果图

[ECMA-376 第四版 Part 1 §20.1.8.20、§20.1.8.24、§20.1.8.25](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 及 Part 1、Part 4 的 `dml-main.xsd` 中，根 `effectDag` 与嵌套 `cont` 共享 `CT_EffectContainer`。可选的 `type` 为 `sib`（默认）或 `tree`，`name` 可省略。与有序且各项至多一次的 `effectLst` 不同，容器允许零到多个效果、嵌套容器或引用，`effect` 必须带 `ref`。

解包 [Open XML SDK 的演示文稿](https://github.com/dotnet/Open-XML-SDK/blob/431ab05cf160248cc3885a4a766026d4f8243792/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestFiles/o09_Performance_typical.pptx)，检查 `ppt/slides/slide5.xml` 的 `a:rPr/a:effectDag`。该页通过第四版 Part 4 的 `pml.xsd` 校验。根的 `name` 是空串，省略 `type`。前两个子项都是 `tree` 容器，先引用 `fillLine`，再分别声明方向为 13500000、2700000 的外阴影，距离同为 38100，颜色分别为 `DDBBFF` 和 `7A5B99`。第三个子项再次引用 `fillLine`。仅检查 XML，未实测 PowerPoint 重存、引用解析或绘制结果。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 设置[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)第一张表中 `Shape_1` 整段文字的字体属性。制作[高亮样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/text-highlights.xlsx)时先复制该表两次。下表列出重开后的属性读数及文件声明。三张表的文字均为 `Hello Drawing`。

| 表序号 | 大小写与等高读数 | 高亮读数 | `cap`、`normalizeH` | `highlight` 子元素 |
| --- | --- | --- | --- | --- |
| 1 | 小型大写、真 | RGB(241, 206, 61) | `small`、`1` | `srgbClr val="F1CE3D"` |
| 2 | 全部大写、假 | 第三强调色，RGB(25, 107, 36) | `all`、`0` | `schemeClr val="accent3"` |
| 3 | 无大写转换、假 | 主题色未设置 | `none`、省略 | 省略 |

前两张表还写出 `kumimoji="0"`、`noProof="0"`、`dirty="0"`、含 `noFill` 的轮廓、`uLnTx` 和 `uFillTx`。第三张表只设置大小写，省略这些声明。前两张表的 `rPr` 和 `endParaRPr` 在填充与高亮之间均有空的 `a:effectLst`，第三张表两处均省略。

[下划线样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/text-underline.xlsx)在同一母本上设置 1.5 磅字符轮廓、单下划线和下划线颜色 RGB(111, 35, 198)。重开后三项读数与设置一致。字符轮廓为 `ln w="19050"`，颜色为主题色 `tx1`。文字填充为 `FFFFFF`。`rPr` 和 `endParaRPr` 各有一个空的 `a:effectLst`。下划线写出 `u="sng"`、`uLnTx` 与 `uFill`，后者含实色填充 `srgbClr val="6F23C6"`。

两份样张的片段与段尾均写出上述格式。脱敏后重开并另存，四份绘图 XML 逐字节一致。用 openpyxl 3.1.3 另存两份样张，四个绘图均未保留原有的 `xdr:sp` 形状。

### 边界输入读取与重存

以每次一份下划线样张副本为合成输入，只修改 `xl/drawings/drawing1.xml` 的首个 `a:rPr`。字符方向元素加在结束标签之前。八种输入的字符属性均通过 Transitional XSD 校验。

| 单项改动 | 规范正文 | XSD | 打开与重存结果 |
| --- | --- | --- | --- |
| 加 `<a:rtl/>`，或显式设 `val="1"`、`val="0"` | §21.1.2.2.8 规定元素存在但省略值时为真 | `CT_Boolean.val` 默认为 0 | 前两种均写出 `<a:rtl/>`，第三种保留 `val="0"` |
| 加 `<a:rtl val="on"/>` 或 `<a:rtl val="off"/>` | §22.9.2.7 定义开关值 | 仅 Transitional 允许这两种拼写 | 两者均提示恢复，均选择“否”，无重存结果 |
| 设 `smtClean="1"` 或 `smtClean="0"` | §21.1.2.3.9 规定省略时为假 | `smtClean` 默认为真 | 两种输入均省略该属性 |
| 用 `<a:uLn w="9525"/>` 替换 `<a:uLnTx/>` | §21.1.2.3.14 允许单独指定线条 | `CT_LineProperties` | 保留 `uLn` 及线宽 9525 |

**待维护者确认**的范围限于省略值的语义解释和恢复提示的适用范围。上述结果只说明该版本对这组输入的反应，无法据此确定智能标记状态或其他宿主的显示行为。

## 未实测范围

未实测非空字符效果列表的重存、Windows、网页版、原生 Strict 写出、实际排版和校对效果、恢复后的内容，以及 `err`、`smtId`、`bmk` 的原生写出。
