# 工作表绘图（`xl/drawings/drawing*.xml`）

工作表与图表工作表均通过 `<drawing r:id="..."/>` 指向 `xl/drawings/drawing*.xml`（`<xdr:wsDr>`），在三类锚点内承载形状、图片、连接线、图表框架、组合图形或外部内容部件。Excel for Mac 在普通工作表中对形状、图表和图片写出 `<xdr:twoCellAnchor>` 并在 `<xdr:cNvPr>` 中附带 `a16:creationId` 扩展，在图表工作表中则以 `<xdr:absoluteAnchor>` 承载图表。

## 规范

依据 ECMA-376 Part 1 §12.3.8、§20.5（SpreadsheetML Drawing `xdr:wsDr`：`CT_TwoCellAnchor`、`CT_OneCellAnchor`、`CT_AbsoluteAnchor`、`CT_Shape`、`CT_Picture`、`CT_Connector`、`CT_GraphicalObjectFrame`、`CT_GroupShape`）与 §20.1（DrawingML Main `a:xfrm`、`a:spPr`、`a:blipFill`、`a:txBody`）：

- **命名空间与关系**：
  - 工作表（`xl/worksheets/sheet*.xml`）或图表工作表（`xl/chartsheets/sheet*.xml`）通过 `<drawing r:id="..."/>` 指向关系类型为 `drawing` 的 `xl/drawings/drawing*.xml`：
    - Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing`；
    - Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/drawing`。
  - 根元素 `<xdr:wsDr>` 命名空间：Transitional 为 `http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing`；Strict 为 `http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing`。
- **三类锚点与六类对象**：
  - `twoCellAnchor`（可选 `editAs="twoCell"|"oneCell"|"absolute"`，必填 `from`、`to`、对象、`clientData`）；
  - `oneCellAnchor`（必填 `from`、`ext`、对象、`clientData`）；
  - `absoluteAnchor`（必填 `pos`、`ext`、对象、`clientData`）；
  - 锚点内对象为 `sp`（形状/文本框）、`pic`（图片）、`cxnSp`（连接线）、`graphicFrame`（常载 `<a:graphic>/<a:graphicData>/<c:chart r:id="..."/>`）、`grpSp`（递归组合图形）或 `contentPart`（外部内容部件 `r:id`）。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

- **[工作表绘图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)（普通工作表绘图）**：
  - 写出 3 个 `<xdr:twoCellAnchor>`：
    - 矩形形状 `<xdr:sp>`（`id="2"`、`name="Shape_1"`、`a:prstGeom prst="rect"`）及 `<xdr:txBody>` 富文本段落（`<a:pPr algn="ctr"/>`、`<a:rPr lang="en-US" sz="1200" b="1">` + `<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>` + `<a:t>Hello Drawing</a:t>`）；
    - 嵌入式图表 `<xdr:graphicFrame>`（`a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"` 内含 `<c:chart r:id="rId1"/>` → `../charts/chart1.xml`）；
    - 图片 `<xdr:twoCellAnchor editAs="oneCell"><xdr:pic>`（`id="4"`、`name="Logo"`、`descr="Red Pixel"`，`<a:blip r:embed="rId2"/>` → `../media/image1.png`）。插入图片及压缩前后的对照见[图片压缩设置](../drawingml/main/blip-compression.md)。
  - 在 `<xdr:cNvPr>` 内附加 `<a:extLst>/<a:ext>/<a16:creationId>` 扩展。改名和复制工作表前后的对照见[绘图对象的创建标识](../drawingml/main/creation-id.md)。
- **[工作表与图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)（图表工作表绘图）**：
  - 图表工作表 `xl/chartsheets/sheet1.xml` 指向的 `xl/drawings/drawing1.xml` 采用 `<xdr:absoluteAnchor>`（`pos x="0" y="0"`、`ext cx="9307413" cy="6065804"`）承载 `<xdr:graphicFrame>` 与 `<c:chart r:id="rId1"/>`。

[形状、图片和图表背景的平铺验证](../drawingml/main/tile.md)覆盖平铺属性（`a:tile`）的原生写出、边界输入及重存。

## 未实测范围

以下分支仅核对 ECMA-376 Part 1 §20.1 / §20.5 XSD，未在 Excel for Mac 中独立触发保存验证，且未覆盖 Windows Excel 与 Excel for the Web：

- Strict 命名空间（`http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing`）的原生保存输出；
- `<xdr:oneCellAnchor>`、`<xdr:cxnSp>` 连接线、`<xdr:grpSp>` 嵌套组合图形与 `<xdr:contentPart>`；
- `<a:pattFill>`、`<a:blip r:link>` 外链图片、`<a:br>`/`<a:fld>` 文本框换行与域字段。
