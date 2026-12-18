# 切片器引用与透视缓存标识

Excel 把切片器缓存引用写在工作簿中，把视图文件引用写在工作表中。透视表样张中的两个切片器共用一份视图文件，分别引用两份缓存。表格样张的工作簿使用 x15 容器，其中的引用仍属于 x14。

## 规范

[MS-XLSX §2.2.4.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e29966e2-5baa-4fcf-84c9-082025e1be13) 和 [§2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 分别列出工作簿与工作表的切片器扩展 URI。下表保留样张中的大小写。表格样张的两个扩展 URI 来自实测，上述两节未列出这两个值。

| 数据来源 | 宿主 | 扩展 URI | 容器与子元素 |
| --- | --- | --- | --- |
| 透视表 | 工作簿 | `{BBE1A952-AA13-448e-AADC-164F8A28A991}` | `x14:slicerCaches/x14:slicerCache` |
| 透视表 | 工作表 | `{A8765BA9-456A-4dab-B4F3-ACF838C121DE}` | `x14:slicerList/x14:slicer` |
| 表格 | 工作簿 | `{46BE6895-7355-4a93-B00E-2C351335B9C9}` | `x15:slicerCaches/x14:slicerCache` |
| 表格 | 工作表 | `{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}` | `x14:slicerList/x14:slicer` |

[§5.4 x14 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165) 的 `CT_SlicerCaches` 和 `CT_SlicerRefs` 均要求至少一个子元素，每项必须带 `r:id`。[§5.3 x15 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e42bbfd7-2a3d-4308-a4f3-30313fc506b9) 的 `slicerCaches` 复用 x14 的 `CT_SlicerCaches`。

按 [§2.3.2.1.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2a393f85-21f9-4a27-a2b7-4867223f4b9a)，切片器缓存通过透视缓存定义扩展的 `pivotCacheId` 关联透视缓存。[§2.6.33](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2924f3f8-a9cb-4b09-8557-fda87770d5bd) 将该属性定义为可选无符号整数。切片器缓存使用此数据源时，该值必须非零。可选布尔属性 `slicerData`、`supportSubqueryNonVisual`、`supportSubqueryCalcMem` 和 `supportAddCalcMems` 的默认值均为假。

### 绘图中如何指定视图

[MS-XLSX §2.4.37](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4c82fc95-9281-45ab-a65b-fdd8f5e4e85e) 的绘图元素 `sle:slicer` 属于 `http://schemas.microsoft.com/office/drawing/2010/slicer`。[§2.6.69](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6f674009-241d-4a26-9f10-ff99047aef96) 要求 `name` 与当前工作表中某个切片器视图的名称一致。[§5.2 XSD](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8ccfc6ad-cdae-4ac6-9643-17d999d1a7e6) 将它声明为必填字符串，并允许一个 `sle:extLst`，其子项使用 DrawingML 2006 命名空间。

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 4 的 `dml-main.xsd` 中，`CT_GraphicalObjectData` 允许零个或多个子元素，`CT_OfficeArtExtension` 要求 `uri` 属性。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

两份样张的 Sales!A1:C5 均含 Region、Product、Amount 三列。四行数据依次为 East/Tea/7、West/Coffee/12、East/Tea/3、North/Coffee/4。

- [透视表切片器](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-pivot.xlsx) 在透视表分析菜单插入 Region 和 Product。工作簿引用 `rId3`、`rId4`，工作表仅引用 `rId3`。重开后，Excel 对象模型报告工作表有两个形状，透视表的切片器计数为零。视图文件中有两个切片器。
- [表格切片器](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-table.xlsx) 使用 openpyxl 3.1.3 建立 SalesTable，再在 Excel 表格菜单插入 Product。工作簿引用 `rId2`，工作表引用 `rId3`。

在两份样张的 `drawing1.xml` 中，`mc:Choice` 下的图形框架在 `a:graphicData` 内写出一个 `sle:slicer`，回退分支为 `xdr:sp`。[§2.2.4.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/666e28a7-56ee-4873-9609-4a46b53bb471) 的选择条件列出 `http://schemas.microsoft.com/office/drawingml/2010/slicer`。样张的 `Requires` 均指向其他命名空间。

| 样张 | `Requires` 及对应命名空间 | 按锚点顺序读取的 `sle:slicer/@name` | `slicer1.xml` 中的视图名 |
| --- | --- | --- | --- |
| 透视表 | `a14`（`http://schemas.microsoft.com/office/drawing/2010/main`） | Region、Product | Region、Product |
| 表格 | `sle15`（`http://schemas.microsoft.com/office/drawing/2012/slicer`） | Product | Product |

透视表样张中，工作簿的 `cacheId` 为 2。透视缓存定义的 `{725AE2AE-9491-48be-B2B4-4EB974FC3084}` 扩展包含 `<x14:pivotCacheDefinition pivotCacheId="1020427277"/>`。两份切片器缓存中的 `tabular` 均引用 1020427277。作为对照，[没有切片器的工作簿](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx) 中两份透视缓存定义均包含空的 `x14:pivotCacheDefinition`。

### 边界输入读取与重存

先在透视表的 Product 字段隐藏 Coffee，保存后用独立副本分别改动一项。重开后工作表均有两个形状。

- 对调工作簿中两个缓存引用的顺序。重存后顺序从 `rId4`、`rId3` 恢复为 `rId3`、`rId4`。
- 将视图和两个缓存文件改名为 `controls.xml`、`regions.xml`、`products.xml`，同步更新关系及内容类型。重存后文件名恢复为 `slicer1.xml`、`slicerCache1.xml` 和 `slicerCache2.xml`。

两份原生样张脱敏后分别用 Excel 重存副本，绘图、视图与切片器缓存 XML 字节未变。

## 未实测范围

同一图形框架内多个切片器、绘图切片器扩展、Windows、Web Excel、Strict 原生写出、损坏引用修复、OLAP 与子查询选项、界面布局均未实测。
