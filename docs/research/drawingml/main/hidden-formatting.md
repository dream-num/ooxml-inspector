# 形状隐藏的填充、线条与效果

PowerPoint for Mac 在本次关闭填充与轮廓时仅写出两处 `noFill`。若输入文件同时含隐藏格式，重存时保留两项扩展。把直接格式换成可见纯色后，同一对扩展消失。Excel 复选框样张另有独立的隐藏效果扩展，其中保留了直接效果列表中没有的外阴影。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.44、§20.1.2.2.15、§20.1.2.2.24 及 Part 1、Part 4 的 `pml.xsd` 和 `dml-main.xsd` 定义形状属性、线条与扩展容器。Strict 与 Transitional 的 `p:spPr` 均采用 `CT_ShapeProperties`，末尾允许一个 `a:extLst`，各 `a:ext` 必须声明 `uri`。两版的 `a` 命名空间分别为 `http://purl.oclc.org/ooxml/drawingml/main` 和 `http://schemas.openxmlformats.org/drawingml/2006/main`。

[MS-ODRAWXML](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/) [§2.3.1.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/3949525a-46f3-4c92-b550-75ee59eb2aaa)、§2.3.1.5、§2.3.1.6 和 [§5.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/869af0ef-665b-4f28-a596-0917474ede26) 定义了 `http://schemas.microsoft.com/office/drawing/2010/main` 下的三个元素。§5.1 导入的 `a` 固定为 Transitional DrawingML。对应填充、线条或效果可见时忽略其隐藏信息。

- `hiddenEffects` 采用 `CT_EffectProperties`，须在 `a:effectLst` 与 `a:effectDag` 中声明一项。
- `hiddenFill` 采用 `CT_FillProperties`，必须在无填充、纯色、渐变、图片、图案和组合填充中声明一项。
- `hiddenLine` 直接采用 `CT_LineProperties`，宽度等属性和填充、虚线、连接、端点及末尾扩展列表等子元素均可省略。线条填充组不含 `grpFill`。

上述三个元素的定义未列出扩展 GUID。下文的 URI 来自样本和重存对照。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

打开[原生画布样张](../../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/shapes-and-background.pptx)副本，在第一页选择圆角矩形，使用“开始”选项卡的形状填充和形状轮廓按钮应用橙色与深青色，保存。再选择“无填充”和“无轮廓”并保存。解包查看 `ppt/slides/slide1.xml`，该形状的 `p:spPr` 在几何之后写出 `a:noFill` 和含 `a:noFill` 的 `a:ln`，未写出隐藏格式。

### 边界输入读取与重存

在上述圆角矩形的 `p:spPr` 末尾加入 `a:extLst`，生成[合成输入](../../../../packages/pptx/tests/fixtures/synthetic/common-slide/hidden-formatting.pptx)。两个 `a:ext` 分别声明以下内容。

| URI | 载荷 |
| --- | --- |
| `{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}` | `a14:hiddenFill` 含纯色填充，RGB 为 `D16D28` |
| `{91240B29-F687-4F45-9708-019B960494DF}` | `a14:hiddenLine` 宽度 25400，含主题色 `accent2` 的纯色填充和圆角连接 |

分别打开合成输入及其以下单独变体并保存副本，解包对照同一形状。前六份均可直接重存，最后一份取消修复。

| 输入 | 结果 |
| --- | --- |
| 合成输入原样 | 整段 `p:spPr` 字节一致 |
| 两处直接的 `a:noFill` 均换成 RGB 为 `FF0000` 的纯色填充 | 直接颜色保留，两项隐藏格式和外层扩展列表消失 |
| 两个 GUID 首段末位分别改为 5 和 8 | 保留改写后的 URI，载荷根上增加空的默认命名空间声明 |
| 清空 `hiddenLine` 的属性和子元素 | 保留空的 `hiddenLine` |
| 在 `hiddenLine` 末尾添加 `a:extLst`，其中 `a:ext uri="urn:test"` 含 `urn:test` 命名空间的 `custom` 元素 | 保留线条内部扩展，`custom` 增加空的默认命名空间声明 |
| 将 `hiddenLine` 的全部子元素换成一个 `a:grpFill` | 保留宽度 25400，丢弃 `grpFill` |
| 清空 `hiddenFill` 的子元素 | 提示修复，未重存 |

## Excel 原生文件检查

[复选框样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/checkbox-anchors.xlsx)的 `xl/drawings/drawing1.xml` 中，编号 1025、1026、1027 的形状都声明了空的直接 `a:effectLst`。三个形状的 `a:extLst` 中，隐藏填充和线条之后均有 URI 为 `{AF507438-7753-43E0-B8FC-AC1667EBCBE1}` 的扩展。`a14:hiddenEffects/a:effectLst` 含 `a:outerShdw`，距离为 35921，方向为 2700000，`algn="ctr"`、`rotWithShape="0"`，颜色为 sRGB `808080`。

## Strict 绘图中的隐藏效果

公开问题 #351 中的 Excel 15.0300 Strict 文件在 `xl/drawings/drawing1.xml` 的 `a14:hiddenEffects` 下使用 Strict 的 `a:effectLst`。解包核对，`a:outerShdw` 的 `dist` 为 35921，`dir` 为 2700000，颜色为 `808080`。这与 §5.1 导入的 Transitional 命名空间不同。报告记录 Excel for Mac 16.118.1 无修复提示，原附件仅做静态检查。该外部文件未经本地制样和脱敏，未实测原件重存。

### Excel for Mac 16.118.1（16.118.26121929，简体中文）副本实测

在上面的复选框样张中，仅将 `drawing1.xml` 的 `xdr` 和 `a` 改为 Strict，将文本基线属性 `baseline="0"` 改为 Strict 百分数 `baseline="0%"`，并在 `a14:hiddenFill`、`a14:hiddenLine` 和 `a14:hiddenEffects` 内局部声明 Transitional 的 `a`。另做一份副本，仅移除三个 `a14:hiddenEffects` 上的局部声明，使其中的效果和颜色沿用 Strict 的 `a`。

两个副本均无修复提示，首张工作表的形状计数均为 3。重存后两份 `drawing1.xml` 中的 `a14:hiddenEffects` 均消失。副本只修改绘图部件，不能据此判断完整 Strict 文件的重存结果或隐藏效果的显示行为。

## 未实测范围

Excel for Mac 16.115.3（16.115.26112915）打开原样张副本时在 18 秒内未返回成功，未确认原因，该版本的检查不涉及 Excel 重存。未实测切换可见性后能否从隐藏格式恢复原色、Strict 原生写出或其他平台。
