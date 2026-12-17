# 工作表绘图 Part（`xl/drawings/drawing*.xml`）

- 对应规范：ECMA-376 Part 1 §12.3.8 / §20.5（SpreadsheetML Drawing `xdr:wsDr`：`CT_TwoCellAnchor`、`CT_OneCellAnchor`、`CT_AbsoluteAnchor`、`CT_Shape`、`CT_Picture`、`CT_Connector`、`CT_GraphicalObjectFrame`、`CT_GroupShape`）与 §20.1（DrawingML Main `a:xfrm`、`a:spPr`、`a:blipFill`、`a:txBody`）
- 实测环境：Microsoft Excel for Mac `16.115.3`（build `16.115.26112915`）
- 黄金样张：`packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx`、`packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx`

## 1. 规范定义摘要

1. **命名空间与关系**：
   - 工作表（`xl/worksheets/sheet*.xml`）或图表工作表（`xl/chartsheets/sheet*.xml`）通过 `<drawing r:id="..."/>` 指向关系类型为 `drawing`（Transitional：`http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing`；Strict：`http://purl.oclc.org/ooxml/officeDocument/relationships/drawing`）的 `xl/drawings/drawing*.xml`。
   - 根元素 `<xdr:wsDr>` 命名空间：Transitional `http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing`；Strict `http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing`。
2. **三类锚点与六类对象**：
   - `twoCellAnchor`（可选 `editAs="twoCell"|"oneCell"|"absolute"`，必填 `from`、`to`、对象、`clientData`）；
   - `oneCellAnchor`（必填 `from`、`ext`、对象、`clientData`）；
   - `absoluteAnchor`（必填 `pos`、`ext`、对象、`clientData`）；
   - 锚点内对象为 `sp`（形状/文本框）、`pic`（图片）、`cxnSp`（连接线）、`graphicFrame`（常载 `<a:graphic>/<a:graphicData>/<c:chart r:id="..."/>`）、`grpSp`（递归组合图形）或 `contentPart`（外部内容部件 `r:id`）。

## 2. 真机 Excel 实测观察

1. **`excel-native/drawing/shapes-chart-picture.xlsx`（普通工作表绘图）**：
   - Excel 原生写出 3 个 `<xdr:twoCellAnchor>`：
     - 矩形形状 `<xdr:sp>`（`id="2"`、`name="Shape_1"`、`a:prstGeom prst="rect"`）及 `<xdr:txBody>` 富文本段落（`<a:pPr algn="ctr"/>`、`<a:rPr lang="en-US" sz="1200" b="1">` + `<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>` + `<a:t>Hello Drawing</a:t>`）；
     - 嵌入式图表 `<xdr:graphicFrame>`（`a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"` 内含 `<c:chart r:id="rId1"/>` → `../charts/chart1.xml`）；
     - 图片 `<xdr:twoCellAnchor editAs="oneCell"><xdr:pic>`（`id="4"`、`name="Logo"`、`descr="Red Pixel"`，`<a:blip r:embed="rId2"/>` → `../media/image1.png`）。
   - Excel 在 `<xdr:cNvPr>` 内附加 `<a:extLst>/<a:ext>/<a16:creationId>` 扩展，解析器安全跳过并可通过 `xmlDocument()` 无损读取。
2. **`excel-native/workbook/sheets-and-chart-tabs.xlsx`（图表工作表绘图）**：
   - 图表工作表 `xl/chartsheets/sheet1.xml` 指向的 `xl/drawings/drawing1.xml` 采用 `<xdr:absoluteAnchor>`（`pos x="0" y="0"`、`ext cx="9307413" cy="6065804"`）承载 `<xdr:graphicFrame>` 与 `<c:chart r:id="rId1"/>`。

3. [形状、图片和图表背景的平铺验证](../drawingml/main/tile.md)覆盖原生写出、边界输入及第三方重存。

## 3. 未实测项

以下分支已按 ECMA-376 Part 1 §20.1 / §20.5 XSD 实现并通过合成单元测试覆盖，但未在真机 Mac Excel 中独立触发保存验证：
- Strict 命名空间（`http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing`）的真机保存输出；
- `<xdr:oneCellAnchor>`、`<xdr:cxnSp>` 连接线、`<xdr:grpSp>` 嵌套组合图形、`<xdr:contentPart>`；
- `<a:pattFill>`、`<a:blip r:link>` 外链图片、`<a:br>`/`<a:fld>` 文本框换行与域字段。
