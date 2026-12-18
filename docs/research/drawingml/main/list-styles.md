# 绘图文本的列表样式

同一份二级列表样式写入四处后，Excel for Mac 重存时保留了形状正文和图表标题中的声明，图例和图表区则只剩空的 `a:lstStyle`。在形状中，列表默认值、各级样式和段落直接声明可以同时存在。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.1.2.2.2、§21.1.2.2.7、§21.1.2.4.12–21 与 Strict、Transitional 的 `dml-main.xsd` 定义了列表样式。两版命名空间不同，下面的结构相同。

- 按 `dml-spreadsheetDrawing.xsd` 和 `dml-chart.xsd`，形状的 `xdr:txBody`、图表的 `c:rich` 和 `c:txPr` 均使用 `CT_TextBody`。其中 `a:bodyPr` 必须在最前，随后是可选的一个 `a:lstStyle`，再后是至少一个 `a:p`。
- `CT_TextListStyle` 依次允许 `a:defPPr`、`a:lvl1pPr` 至 `a:lvl9pPr` 和 `a:extLst`，每项均可省略，至多一次。正文建议按级别递增排列，XSD 用 `sequence` 强制顺序。两版 XSD 都接受跳过中间级别，拒绝倒序、重复、第十级和扩展列表后的段落样式。
- `defPPr` 是默认段落属性。九个级别分别对应段落的 `lvl` 值 0 至 8。默认值和各级声明都使用与 `a:pPr` 相同的 `CT_TextParagraphProperties`，可分别声明[项目符号](paragraph-bullets.md)、[默认字符属性](paragraph-defaults.md)及扩展。`a:extLst` 中的 `a:ext` 必须声明 `uri`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

打开[绘图母本](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)，通过 AppleScript 把矩形文字的 `indent level` 从 1 改为 3，设置无序项目符号。重开后读到 3 和 `bullet type unnumbered`。在 `xl/drawings/drawing1.xml` 中，`a:lstStyle` 仍为空，级别和圆点写在段落自身。以下节选保留了相邻元素的顺序。

```xml
<a:lstStyle/>
<a:p>
  <a:pPr marL="914400" lvl="2" indent="0" algn="ctr"><a:buChar char="•"/></a:pPr>
  <!-- 省略文字和段尾格式 -->
</a:p>
```

### 边界输入读取与重存

从绘图母本分别删除 `a:lstStyle` 和在其中加入空的 `<a:lvl4pPr/>`。重存前一份时，Excel 补写 `<a:lstStyle/>`。后一份仍保留空的第四级。

再从[段落格式样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/paragraph-defaults.xlsx)构造两份输入。在第一份的下列四处都写入 `<a:lstStyle><a:lvl2pPr algn="l"/></a:lstStyle>`。第二份在四处分开设置，结果见[Excel 重存件](../../../../packages/xlsx/tests/fixtures/excel-resaved/drawing/list-styles.xlsx)。

| 位置 | 第一份重存 | 第二份合成输入 | 第二份重存 |
| --- | --- | --- | --- |
| 形状 `xdr:txBody` | 保留二级 | 默认右对齐，一级星号，三级居中，九级默认字符加粗 | 四项均保留，省略的级别未补齐 |
| 标题 `c:rich` | 保留二级 | `<a:lvl2pPr algn="l"/>` | 保留二级 |
| 图例 `c:txPr` | 空列表 | `<a:lvl4pPr/>` | 空列表 |
| 图表区 `c:txPr` | 空列表 | `<a:defPPr rtl="0"/><a:lvl9pPr lvl="3"/>` | 空列表 |

表中的空列表均为 `<a:lstStyle/>`。规范允许 `c:txPr` 包含这些级别声明。清空列表是本次 Excel 重存的结果。第二份重存件的形状仍单独声明 `<a:pPr algn="ctr"/>`。脱敏后再次打开保存，`xl/drawings/drawing1.xml` 和 `xl/charts/chart1.xml` 都逐字节相同。

## openpyxl 3.1.3 实测

用 `load_workbook` 打开上述 Excel 重存件，再调用 `save` 另存。图表标题仍有二级样式，图例仍有空列表。图表区的 `c:txPr` 和绘图中的矩形均未保留。

## 未实测范围

未实测 Windows 和 Web 版 Excel、Strict 原生写出、通过界面创建非空列表样式，以及多级继承后的显示效果。乱序与重复只做了 XSD 校验。
