# 绘图文本的字体声明

Excel for Mac 在形状文本中分别写出拉丁、东亚和符号字体。同为 Arial，形状还写出字形分类、字体族和字符集，图表区只写名称。东亚字体的 `charset` 可为负数，例如 Microsoft YaHei 写出 `-122`，MS Gothic 写出 `-128`。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.1.2.3.1、3、7、10 分别定义复杂文字字体 `a:cs`、东亚字体 `a:ea`、拉丁字体 `a:latin` 和符号字体 `a:sym`。Part 1 与 Part 4 的 `dml-main.xsd` 对这四项的规定一致。

[默认字符属性、片段和段尾的字符属性](paragraph-defaults.md)共用 `CT_TextCharacterProperties`。四项均可省略，各至多一个，依次为 `latin`、`ea`、`cs`、`sym`，位于下划线填充之后、超链接之前。各项使用 `CT_TextFont`（附录 A.4.1），只含属性。

| 属性 | 正文与 XSD |
| --- | --- |
| `typeface` | 必填。`ST_TextTypeface`（§20.1.10.80）以字符串保存名称，允许空串 |
| `panose` | 可选。`ST_Panose`（§22.9.2.8，`shared-commonSimpleTypes.xsd`）规定 10 字节的十六进制数据，即 20 个十六进制数字 |
| `pitchFamily` | 可选，默认 0。正文按字节描述，高四位表示字体族，低四位表示字宽类型。XSD 的 `ST_PitchFamily` 进一步限定为 0–2、16–18、32–34、48–50、64–66、80–82 |
| `charset` | 可选，默认 1。正文用十六进制编号说明字符集，属性类型为有符号的 `xsd:byte`，范围 −128 至 127。编号 `0x86` 对应十进制值 −122 |

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 将[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的第一张工作表复制三次。对每张表的 `Shape_1` 整个文本范围设置字体。`font name`、`east asian name`、`font name other` 分别对应下表的 `latin`、`ea`、`sym`。

[四表样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/text-fonts.xlsx)中，`a:rPr` 与 `a:endParaRPr` 的字体声明一致。各属性独立设置时与组合设置时的写出值一致。表中的“省略”表示没有该属性。

| 表序号 | 元素 | 设置及读回的字体名称 | `panose` | `pitchFamily` | `charset` |
| --- | --- | --- | --- | --- | --- |
| 1 | `latin` | Arial | `020B0604020202020204` | 34 | 0 |
| 1 | `ea` | Microsoft YaHei | `020B0503020204020204` | 34 | −122 |
| 1 | `sym` | Times New Roman | `02020603050405020304` | 18 | 0 |
| 2 | `latin` | Times New Roman | `02020603050405020304` | 18 | 0 |
| 2 | `ea` | MS Gothic | `020B0609070205080204` | 49 | −128 |
| 3 | `latin`、`sym` | Wingdings | 省略 | 2 | 2 |
| 4 | `latin` | PingFang SC | 省略 | 省略 | 省略 |

[图表与形状的对照样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/paragraph-defaults.xlsx)中，图表区的 `a:defRPr` 在 `latin`、`ea` 和 `cs` 中都只写出 `typeface="Arial"`。形状中的 Arial 还带有上表列出的三个属性。

### 边界输入读取与重存

脱敏后重开四表样张的副本，八项字体名称均与设置值相同。重存后的四个绘图 XML 与脱敏前逐字节一致。用 openpyxl 3.1.3 另存四表样张，四个绘图中均未保留原有的 `xdr:sp` 形状。

在超出 `ST_PitchFamily` 18 值枚举但合法的 `xsd:byte` 范围内，亦在原生 Office 文件中观测并经真机实测（Excel / PowerPoint for Mac `16.115.3 (16.115.26112915)`）：

- 原生文件记录：Microsoft Excel 写出 `<a:latin typeface="宋体" panose="02010600030101010101" pitchFamily="7" charset="-122"/>`；Microsoft Office PowerPoint `16.0000` 写出 `<a:latin typeface="Helvetica Neue Light" pitchFamily="-84" charset="0"/>`；Microsoft Macintosh PowerPoint `16.0000` 写出 `<a:ea typeface="ヒラギノ角ゴ Pro W3" pitchFamily="-111" charset="-128"/>`。
- 真机重存验证：PowerPoint for Mac `16.115.3` 打开含 `pitchFamily="-84"` 的原生演示文稿**无修复弹窗**，重存后原样保留 `pitchFamily="-84"`；Excel for Mac `16.115.3` 单变量探测将图表 `<a:latin typeface="+mn-lt" pitchFamily="7"/>` 打开**无修复弹窗**，重存后原样保留 `pitchFamily="7"`（`pitchFamily="-111"` 仅观测自原生 PowerPoint 16 文件，未单独重存）。

## 未实测范围

未实测 Windows、网页版、原生 Strict、字体缺失时的替代、不同字体安装环境下的属性值、复杂文字字体的附加属性、非法属性的重存或实际显示效果。
