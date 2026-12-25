# 工作表与图表工作表的页眉页脚绘图

两版 SpreadsheetML 都定义了 `drawingHF`，微软条注说明 Excel 会忽略它。21 份公开页眉图片文件使用 Transitional 的 `legacyDrawingHF` 引用 VML。其中一张工作表分别引用批注框和页眉图片，两个部件各有自己的关系 ID。

## 规范

- [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.37 和两版 `sml.xsd` 的 `CT_DrawingHF` 要求 `r:id` 指向独立的 DrawingML 部件。18 个可选的无符号整数分别标识位置。首字母 `l/c/r` 表示左、中、右，第二个字母 `h/f` 表示页眉、页脚，末字母 `o/e/f` 区分奇数页、偶数页、首页。页面设置另见 §18.3.1.46。[MS-OI29500 §2.1.617](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/654ae620-2cb4-4d9c-aa31-e2ae86f121fc) 说明 Excel 忽略该元素。
- 在 `CT_Worksheet` 与 `CT_Chartsheet` 中，`drawingHF` 都可省略，最多一次，在普通绘图之后、背景图之前。Transitional 还允许在普通绘图与 `drawingHF` 之间依次写 `legacyDrawing` 和 `legacyDrawingHF`。Part 4 §15.3.1.2 要求后者通过显式关系指向页眉页脚 VML 部件。
- Part 4 §19.1.2.11、§19.1.2.19 及 `vml-main.xsd` 的 `CT_Shape`、`CT_ImageData` 允许同一形状多次写 `v:imagedata`。来源 `src`、标题 `o:title`、关系 `o:relid`、`r:id`、`r:pict` 与链接 `o:href`、`o:althref`、`r:href` 是不同的可选属性。
- 两版的 `CT_DrawingHF` 和 Transitional 的 `CT_ImageData` 均只允许属性，不允许子元素或字符数据。

## 文件与边界核对

解压 XlsxWriter 公开比对文件（版本 `c111f6cd`，`header_image01.xlsx` 至 `header_image20.xlsx` 及 `header_image22.xlsx`），沿工作表关系表检查 24 个页眉页脚 VML 部件，共有 46 个图片形状。未发现工作表直接声明 `drawingHF`。

- 第 08 份的同一张工作表将 `legacyDrawing` 指向 `vmlDrawing1.vml`，其中有 `ObjectType="Note"`。另一个 `legacyDrawingHF` 指向 `vmlDrawing2.vml`，其中形状 `LH` 的图片声明为 `o:relid="rId1" o:title="red"`。
- 第 17 份的页眉和页脚均写出 `&L&G&C&G&R&G`。六个形状依次为 `LH`、`CH`、`RH`、`LF`、`CF`、`RF`，图片关系交替引用 `rId1`、`rId2`。
- 用 lxml 6.1.1 将 `<sheetData/>` 和一份 `drawingHF` 放入最小工作表，分别按两版 `sml.xsd` 验证。两版均接受显式空的 `r:id`、编号 `-0` 和 `4294967295`，拒绝缺失 `r:id` 与编号 `4294967296`。将 `drawingHF` 的空内容换为一个空格、普通文字或子元素，均未通过验证。

## 未实测范围

公开文件的生成应用与版本未知。桌面会话锁屏，未实测 Excel 原生写出、打开和重存，未验证页面效果、Strict 文件和图表工作表的原生声明。未访问图片链接。
