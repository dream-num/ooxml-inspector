# 绘图对象的创建标识（`a16:creationId`）

Excel for Mac 复制工作表后，样张中的形状、图表框架和图片沿用了原表的 `cNvPr/@id` 数字编号，三个对象的 `a16:creationId/@id` 均发生变化。仅给形状和图片改名时，两类标识均保持不变。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.5.2.8、§20.1.2.2.8、§20.1.2.2.14–15 以及 Part 1、Part 4 的 `dml-spreadsheetDrawing.xsd` 和 `dml-main.xsd` 定义了以下结构。

- `xdr:cNvPr` 使用 `CT_NonVisualDrawingProps`，必填属性为数字编号 `id` 和名称 `name`。可选子元素依次为 `a:hlinkClick`、`a:hlinkHover`、`a:extLst`，各至多一次。
- `a:extLst` 允许零到多个 `a:ext`。每项必须有 `uri`（`xsd:token`）。`CT_OfficeArtExtension` 允许零到多个载荷元素。
- Strict 与 Transitional 的上述约束相同。`a:` 的命名空间分别为 `http://purl.oclc.org/ooxml/drawingml/main` 和 `http://schemas.openxmlformats.org/drawingml/2006/main`。宿主命名空间见[工作表绘图](../../xlsx/drawing.md)。

[MS-ODRAWXML §2.25.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/f4da5f85-bb28-4ea4-859f-f1e23801f737)、[§2.25.3.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/7b70d634-1469-4275-bc1f-f77375d39641) 与 [§5.23](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/55a2958e-599f-46a0-8812-029155d485cb) 定义了 `http://schemas.microsoft.com/office/drawing/2014/main` 下的 `creationId`。该元素没有子元素，`id` 属性可省略。声明时使用 `ST_Guid`，按 ECMA-376 Part 1 §22.9.2.4 和 `shared-commonSimpleTypes.xsd`，值带花括号，五段大写十六进制数字的长度依次为 8、4、4、4、12。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

对[工作表绘图样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)分别执行直接保存、改名、复制工作表和改名后复制工作表。改名时把 `Shape_1` 改为 `RenamedBox`，把 `Logo` 改为 `RenamedLogo`。复制时在同一工作簿内将副本放在原表之后。

四组文件中，三个对象的 `xdr:cNvPr/a:extLst` 均含 `uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"` 的 `a:ext`，各有一个 `a16:creationId`。该 URI 和单个载荷的组合来自样张观察。上述扩展条款只定义了载荷，未指定这一 URI。

[改名后复制的样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/drawing-creation-id.xlsx)中，两张表的对象名称和数字编号相同。以下为两个绘图部件中实际写出的创建标识。

| 对象与编号 | 原表 `drawing1.xml` | 副本 `drawing2.xml` |
| --- | --- | --- |
| 形状 2 | `{00000000-0008-0000-0000-000002000000}` | `{6E1F9DFE-B1A0-7E4F-A4E1-51467117F038}` |
| 图表框架 3 | `{00000000-0008-0000-0000-000003000000}` | `{DDD919D5-0FC2-D849-B83A-852DE79899FC}` |
| 图片 4 | `{00000000-0008-0000-0000-000004000000}` | `{8A6C215B-9945-3C4A-A1BE-66D7B86D1DED}` |

### 边界输入读取与重存

直接保存和仅改名时，三个创建标识均与母本一致。仅复制工作表也得到三个不同于原表的新标识，其值与表中副本一列不同。将改名后复制的样张脱敏，再用 Excel 打开并保存，六个 `xdr:cNvPr` 元素的 XML 均逐字节不变。

## 未实测范围

Windows、Web、Strict 原生输出和单独复制对象未实测。未实测 Excel 重存省略 `id`、小写 GUID、大小写不同的 URI 或同一扩展内多个载荷的输入。上述样张不能证明创建标识跨文件唯一。
