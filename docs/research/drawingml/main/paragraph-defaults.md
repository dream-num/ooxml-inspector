# 段落默认字符格式与字距

Excel for Mac 将图表区与图例的字符格式分别写入各自的 `a:pPr/a:defRPr`。图例只列出字号和斜体，标题的富文本段落则有一个空的 `a:defRPr`。同一工作表中，形状的字距设置出现在文本片段和段尾。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 与 Part 4 的 `dml-main.xsd` 对以下结构的规定一致。

- Part 1 §21.1.2.2.6–7、§21.1.2.2.4 和 §21.1.2.2.3 定义段落、段落属性、域和段尾。段落可依次有一个 `a:pPr`、任意多个文本片段和一个 `a:endParaRPr`。域 `a:fld` 内的 `a:pPr` 也可省略，位置在 `a:rPr` 之后、`a:t` 之前。
- §21.1.2.3.2、§21.1.2.3.9 及附录 A.4.1 中，`CT_TextParagraphProperties` 在制表位列表之后、扩展列表之前允许一个 `a:defRPr`。它与 `a:rPr`、`a:endParaRPr` 共用 `CT_TextCharacterProperties`。段落属性和字符属性各有独立的可选 `a:extLst`。
- 字号 `sz` 和启用字距调整的最小字号 `kern` 均以百分之一磅为单位，整数范围分别为 100–400000 和 0–400000。字符间距 `spc` 允许 −400000 至 400000 的整数（百分之一磅），也允许带单位的 `ST_UniversalMeasure`（§20.1.10.67、§20.1.10.72–74）。
- 下划线 `u` 采用 §20.1.10.81 的区分大小写枚举。`a:latin`、`a:ea` 和 `a:cs` 均使用 `CT_TextFont`，必须声明 `typeface`（§21.1.2.3.7、§21.1.2.3.3、§21.1.2.3.1）。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

在[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的第一张表上用 AppleScript 设置图表标题为 `Revenue`，显示图例，将图表区字体设为 Arial、14 磅、粗体，图例设为 16 磅、斜体。在形状 `Shape_1` 的整个文本范围上设置 Arial、18 磅、粗体、斜体，`kerning` 为 11 磅，`spacing` 为 1.25 磅。

[字符格式样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/paragraph-defaults.xlsx)的 `xl/charts/chart1.xml` 中，以下三个文本主体各有一个段落。

| 文本主体 | `a:p/a:pPr/a:defRPr` 的声明 |
| --- | --- |
| 图表区 `c:chartSpace/c:txPr` | `sz="1400" b="1"`，`latin`、`ea`、`cs` 的 `typeface` 均为 Arial |
| 图例 `c:legend/c:txPr` | `sz="1600" i="1"`，未声明粗体或字体名称 |
| 标题 `c:title/c:tx/c:rich` | `<a:defRPr/>` |

`xl/drawings/drawing1.xml` 中，形状的 `a:pPr` 只有 `algn="ctr"`。其 `a:rPr` 和 `a:endParaRPr` 均含 `sz="1800" b="1" i="1" kern="1100" spc="125"`，以及 `typeface="Arial"` 的 `a:latin`。

### 边界输入读取与重存

只修改形状字体时，形状的段落仍无 `a:defRPr`。只修改图表时，形状的字符属性未增加 `kern` 和 `spc`。重新打开脱敏样张后，图表区和图例分别读到 14 和 16 磅，形状的 `kerning` 和 `spacing` 分别为 11 和 1.25 磅。重存后上述图表和绘图 XML 均逐字节不变。

## 未实测范围

未实测 Windows、Web、Strict 原生输出、域内段落属性、带单位的字符间距或段落与字符扩展的重存。没有从省略的属性推断最终显示格式。
