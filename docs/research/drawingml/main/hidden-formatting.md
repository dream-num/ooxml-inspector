# 形状隐藏的填充与线条

PowerPoint for Mac 在本次关闭填充与轮廓时仅写出两处 `noFill`。若输入文件同时含隐藏格式，重存时保留两项扩展。把直接格式换成可见纯色后，同一对扩展消失。

## 规范

[ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §19.3.1.44、§20.1.2.2.15、§20.1.2.2.24 及 Part 1、Part 4 的 `pml.xsd` 和 `dml-main.xsd` 定义形状属性、线条与扩展容器。Strict 与 Transitional 的 `p:spPr` 均采用 `CT_ShapeProperties`，末尾允许一个 `a:extLst`，各 `a:ext` 必须声明 `uri`。两版的 `a` 命名空间分别为 `http://purl.oclc.org/ooxml/drawingml/main` 和 `http://schemas.openxmlformats.org/drawingml/2006/main`。

[MS-ODRAWXML](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/) §2.3.1.5、§2.3.1.6 和 [§5.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/869af0ef-665b-4f28-a596-0917474ede26) 定义了 `http://schemas.microsoft.com/office/drawing/2010/main` 下的两个元素。§5.1 导入的 `a` 固定为 Transitional DrawingML。对应填充或线条可见时忽略其隐藏信息。

- `hiddenFill` 采用 `CT_FillProperties`，必须在无填充、纯色、渐变、图片、图案和组合填充中声明一项。
- `hiddenLine` 直接采用 `CT_LineProperties`，宽度等属性和填充、虚线、连接、端点及末尾扩展列表等子元素均可省略。线条填充组不含 `grpFill`。

上述两节未列出扩展 GUID。下文的 URI 来自样本和重存对照。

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

## 未实测范围

未实测切换可见性后能否从隐藏格式恢复原色、Strict 原生写出、其他 Office 应用或其他平台。
