# 图表元素的样式声明

图表可分别关联样式和[配色](./chart-color-style.md)。Mac Excel 七份原生样式使用的关系地址含 `2011`，与 MS-ODRAWXML 列出的 `2012` 不同。七份样式的标记均为 5 磅圆点，样式编号共有六种。

## 规范

[MS-ODRAWXML §2.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/d19093d2-c15c-42da-9a5d-9f6642fa9f31) 指定内容类型为 `application/vnd.ms-office.chartstyle+xml`，来源关系类型为 `http://schemas.microsoft.com/office/2012/relationships/chartStyle`。

[§2.8.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/4019845e-6b38-47b0-88b9-c6d739e7292f) 与 [§5.15 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/a7bb9c01-d274-47ee-a16a-90e26877e8a4) 定义 `cs:chartStyle`。其中 `cs` 代表 `http://schemas.microsoft.com/office/drawing/2012/chartStyle`，`a` 引用 `http://schemas.openxmlformats.org/drawingml/2006/main`。该架构未另列 Strict 命名空间。可选的 `id` 是无默认值的无符号 32 位整数。

根元素按固定顺序包含 29 个必填样式条目。另有三个可选元素，各至多一次。`dataLabelCallout` 位于 `dataLabel` 之后，`dataPointMarkerLayout` 位于 `dataPointMarker` 之后，`extLst` 位于末尾。

| 声明 | §2.8.3.4–8、§2.8.4.3–12 与 §5.15 的约束 |
| --- | --- |
| 样式条目 | 依次包含必填的 `lnRef`、`fillRef`、`effectRef`、`fontRef`。前两者之间可插入一个 `lineWidthScale`，类型为 `xsd:double`，XSD 声明默认值 `1.0`。四个引用之后依次可有 `spPr`、`defRPr`、`bodyPr`、`extLst`，各至多一次 |
| 引用 | `idx` 必填。前三个引用使用无符号 32 位矩阵索引，字体引用取 `major`、`minor` 或 `none`（[ECMA-376 Part 1](https://ecma-international.org/publications-and-standards/standards/ecma-376/) §20.1.10.57、§20.1.10.25）。引用内先是一个可选的 DrawingML 颜色，再是一个可选的 `cs:styleClr` |
| 样式颜色 | `val` 可选，允许无符号整数、`auto` 和任意字符串。可按顺序包含零个或多个 `a:EG_ColorTransform` 变换 |
| 修饰符 | 样式条目和引用均可用 `mods` 声明空白分隔的列表。条目列举 `allowNoFillOverride` 与 `allowNoLineOverride`，引用列举 `ignoreCSTransforms`，两种列表项均允许其他字符串 |
| 标记布局 | `symbol` 和 `size` 均可省略。`symbol` 取 `circle`、`dash`、`diamond`、`dot`、`plus`、`square`、`star`、`triangle` 或 `x`。`size` 是 2 至 72 的整数，单位为磅 |
| 扩展 | 根元素和条目中的 `cs:extLst` 均为 `a:CT_OfficeArtExtensionList`，每个 `a:ext` 必填 `uri` |

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 读取第一张工作表上的图表类型，解包核对各图表的关系文件与目标样式。制样过程见 [ChartEx 数据与坐标轴](./chart-ex.md)和[绘图分支](../xlsx/drawing-alternatives.md)。

| 原生样张 | 读到的图表 | 样式文件与编号 |
| --- | --- | --- |
| [混合图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx) | 折线图、直方图 | 折线图没有样式关系，直方图关联 `style1.xml`，编号 366 |
| [五种图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-series.xlsx) | 箱形图、树状图、旭日图、排列图、漏斗图 | 依次关联 `style1.xml` 至 `style5.xml`，编号为 406、410、381、366、419 |
| [瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx) | 瀑布图 | 关联 `style1.xml`，编号 395 |

**关系类型与规范不同。** 七幅扩展图表均通过 `rId1` 指向样式，关系类型是 `http://schemas.microsoft.com/office/2011/relationships/chartStyle`。七份样式都写出了 29 个必填条目、`dataLabelCallout` 与 `dataPointMarkerLayout`，没有写出 `lineWidthScale` 和扩展。直方图的 `dataPoint` 中有 `<cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef>`。

### 边界输入读取与重存

用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)分别保存三个原生文件的独立副本。样式关系类型与目标不变，七份样式 XML 与各自原件逐字节相同。用 openpyxl 3.1.3 另存这三个文件后，均未找到 `xl/charts/style*.xml`。

## 未实测范围

未实测 Windows、Web、原生 Strict、2012 关系地址的 Excel 重存、普通图表关联样式的 Excel 写出、显式线宽倍率、同一引用内两种颜色共存、扩展及最终显示格式。
