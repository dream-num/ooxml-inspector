# 图表配色与变体

图表通过自己的关系文件关联配色。MS-ODRAWXML 列出的关系地址含 `2012`，Mac Excel 原生样张的关系地址含 `2011`。两者描述的配色根元素均使用 `2012/chartStyle` 命名空间。

## 规范

[MS-ODRAWXML §2.1.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f9aca266-091b-4e55-823d-6db959a55010) 给出内容类型 `application/vnd.ms-office.chartcolorstyle+xml` 和来源关系类型 `http://schemas.microsoft.com/office/2012/relationships/chartColorStyle`。配色提供图表样式中占位色的候选颜色。

[§2.8.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/cbc9320a-ecf8-4dc2-80dc-4e4bda8f9045) 和 [§5.15 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/a7bb9c01-d274-47ee-a16a-90e26877e8a4) 定义根元素 `cs:colorStyle`。其中 `cs` 代表 `http://schemas.microsoft.com/office/drawing/2012/chartStyle`，`a` 引用 `http://schemas.openxmlformats.org/drawingml/2006/main`。此架构没有另列 Strict 命名空间。

[§2.8.3.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/93087d0b-22d2-41e2-a2b7-a7bea8f18524) 要求 `meth` 指定颜色索引的映射方法。`id` 是可选的无符号 32 位整数。两项均无默认值。§2.8.4.1 将 `ST_ColorStyleMethod` 定义为[五个枚举值](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/e26bbba2-f2aa-4465-a867-f5d99836129c)和 `xsd:string` 的联合，允许枚举外的字符串。

子元素依次为以下三组。

| 元素 | 数量与作用 |
| --- | --- |
| `a:EG_ColorChoice` 中的颜色 | 至少一个。支持 `scrgbClr`、`srgbClr`、`hslClr`、`sysClr`、`schemeClr` 和 `prstClr`。每种颜色可带自身的变换 |
| [`cs:variation`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/cd07da0e-c5de-478d-8cc5-f345314a73c0) | 零个或多个。每项包含零个或多个 `a:EG_ColorTransform` 变换，按顺序追加到每种颜色上。空变体表示该组没有追加变换 |
| `cs:extLst` | 可选，至多一个。类型为 `a:CT_OfficeArtExtensionList`，包含 `a:ext`，每项必填 `uri` |

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

用 AppleScript 读取三个原生文件第一张工作表的图表类型，解包核对对应图表的关系文件。制样过程见 [ChartEx 数据与坐标轴](./chart-ex.md)和[绘图分支](../xlsx/drawing-alternatives.md)。

| 样张 | 读到的图表 | 配色关系 |
| --- | --- | --- |
| [混合图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-mixed.xlsx) | 折线图、直方图 | 折线图没有配色关系，直方图的 `chartEx1.xml.rels` 通过 `rId2` 指向 `colors1.xml` |
| [五种图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-series.xlsx) | 箱形图、树状图、旭日图、排列图、漏斗图 | 五幅图分别指向 `colors1.xml` 至 `colors5.xml`，五份文件内容相同 |
| [瀑布图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chartex-waterfall.xlsx) | 瀑布图 | 指向 `colors1.xml` |

**关系类型与规范不同。** 七条关系均为 `http://schemas.microsoft.com/office/2011/relationships/chartColorStyle`。内容类型与 §2.1.1 一致。七份配色均为 `meth="cycle"`、`id="10"`，依次写出 `accent1` 至 `accent6` 六个方案色和九个变体。第一项为空，第二项只含 `<a:lumMod val="60000"/>`，第三项依次为 `<a:lumMod val="80000"/>` 和 `<a:lumOff val="20000"/>`。

### 边界输入读取与重存

用[重存脚本](../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh)在独立副本上保存。三份文件的配色关系类型与目标均不变，七个配色部件与各自原件逐字节相同。用 openpyxl 3.1.3 分别读取并另存三份文件，输出中均未找到 `xl/charts/colors*.xml`。

## 未实测范围

未实测 Windows、Web、原生 Strict、2012 关系地址的 Excel 重存、普通图表关联配色的 Excel 写出、其他映射方法、扩展条目及最终显示色。
