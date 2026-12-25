# SmartArt 图示关系

Excel for Mac 重存合成工作簿时，五个图示部件的关系都位于工作表主绘图的关系表中。规范要求 `dgm:relIds` 同时声明四个属性。单缺 `r:dm` 时 Excel 提示修复，单缺 `r:lo`、`r:qs` 或 `r:cs` 时均无提示打开并保留五个图示部件与五条关系，其中单缺 `r:lo` 的重存已核对补回全部四个属性。

## 规范

- [ECMA-376 第四版](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §21.4.2.22、§22.8.2.1、附录 A.5.3 及 Part 4 的 `dml-diagram.xsd` 规定，Strict 与 Transitional 的 `CT_RelIds` 均无子元素，必填属性 `r:dm`、`r:lo`、`r:qs`、`r:cs` 分别指向图示数据、布局、快速样式和配色。属性类型 `ST_RelationshipId` 基于字符串。
- [MS-ODRAWXML §2.10.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/66cc6c59-45c6-438e-82ba-7d67de771f68) 中，图示数据扩展 `dsp:dataModelExt` 的无前缀属性 `relId` 标识绘图缓存。[§2.1.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/ec96c9e0-757a-4f24-9725-c52d3c34e310) 规定，SpreadsheetML 中此关系从宿主绘图部件发出，类型为 `http://schemas.microsoft.com/office/2007/relationships/diagramDrawing`。

## Excel for Mac 16.118.1（16.118.26121929，zh-CN）实测

### 合成输入与重存

以 Excel 原生[圆角矩形工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/rounded-rectangle.xlsx)为底稿，将 PowerPoint 原生[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx)的 `ppt/diagrams/` 下的 `data1.xml`、`layout1.xml`、`quickStyle1.xml`、`colors1.xml`、`drawing1.xml` 复制到 `xl/diagrams/`，在 `[Content_Types].xml` 中添加对应的五项 `Override`。

在 `xl/drawings/drawing1.xml` 末尾追加 `xdr:twoCellAnchor`，其 `xdr:graphicFrame` 内的 `a:graphicData` 使用 `uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"`，直接包含声明四个属性的 `dgm:relIds`。在 `xl/drawings/_rels/drawing1.xml.rels` 中添加五条关系，并将 `xl/diagrams/data1.xml` 内的 `dsp:dataModelExt/@relId` 改为该关系表中的绘图缓存关系 ID。

Excel 无修复提示打开。重存后五个图示部件和五条关系均保留，关系重新编号如下。

| 重存后的声明 | 关系类型末段 | 相对于主绘图的目标 |
| --- | --- | --- |
| `r:dm="rId3"` | `diagramData` | `../diagrams/data1.xml` |
| `r:lo="rId4"` | `diagramLayout` | `../diagrams/layout1.xml` |
| `r:qs="rId5"` | `diagramQuickStyle` | `../diagrams/quickStyle1.xml` |
| `r:cs="rId6"` | `diagramColors` | `../diagrams/colors1.xml` |
| `dsp:dataModelExt/@relId="rId7"` | `diagramDrawing` | `../diagrams/drawing1.xml` |

### 边界输入读取与重存

分别复制完整合成输入，每次只删除 `dgm:relIds` 的一个属性，保留关系表和全部目标。无修复提示时重存并解包核对。

| 删除的属性 | 打开结果 | 重存结果 |
| --- | --- | --- |
| `r:dm` | 提示“发现‘…’中的部分内容有问题…”，取消修复 | 未重存 |
| `r:lo` | 无修复提示 | 补回布局，四项依次为 `rId3`、`rId4`、`rId5`、`rId6` |
| `r:qs` | 无修复提示 | 保留全部五个图示部件与五条关系（未展开核对 `dgm:relIds` 属性补写） |
| `r:cs` | 无修复提示 | 保留全部五个图示部件与五条关系（未展开核对 `dgm:relIds` 属性补写） |

三份重存结果均保留全部五个部件和五条关系。对后三种单属性缺失，Excel 的读取行为比 XSD 宽松。

## 未实测范围

未实测在 Excel 中原生创建 SmartArt（本次样张为合成输入）、Windows 版或网页版 Excel、Strict 工作簿、图表工作表及页眉页脚绘图（`drawingHF`）。未实测同时省略 `r:lo`、`r:qs`、`r:cs` 中多项、显式空串（如 `r:dm=""`）、`dgm:relIds` 内包含意外子元素以及关系缺失、目标悬空或外部关系的打开与重存行为。
