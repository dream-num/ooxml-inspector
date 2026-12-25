# 图表内部的形状和文字

图表内部形状的坐标相对于图表，形状名称不能说明是否含有文字。

## 规范

[ECMA-376 第四版 Part 1 §14.2.2、§21.2.2.221、§21.3](https://ecma-international.org/publications-and-standards/standards/ecma-376/) 区分两处同名元素。图表空间中的 `c:userShapes` 通过图表自己的 `chartUserShapes` 关系引用绘图部件，目标根 `c:userShapes` 才包含锚点。第四版 Part 1 和 Part 4 的 `dml-chartDrawing.xsd` 都将标记坐标限制到闭区间 [0, 1]，绝对尺寸锚点的 `ext` 使用 `a:CT_PositiveSize2D`。

Part 4 §12.1.2 与 Part 1 §14.2.2 的关系类型分别为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes`、`http://purl.oclc.org/ooxml/officeDocument/relationships/chartUserShapes`。两版 `dml-chart.xsd` 的 `CT_ChartSpace` 均允许零或一个直接 `userShapes`，其 `CT_RelId` 要求有 `r:id`。目标部件的根使用 `cdr:CT_Drawing`。[MS-OI29500 §2.1.24](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/3a29b98e-d48f-444f-a30c-e872a4ebc349) 另说明 Office 允许该绘图再关联图片。

## 样张与复核

1. 解包 [Apache POI 演示文稿](https://github.com/apache/poi/blob/e34e5aa20f91862c692afa6f5da86c5f1f32083f/test-data/slideshow/aascu.org_workarea_downloadasset.aspx_id%3D5864.pptx)，沿 `ppt/charts/chart4.xml` 的 `rId2` 找到 `ppt/drawings/drawing1.xml`。两个相对锚点依次包含 ID 3 的 `Straight Connector 2` 和 ID 5 的 `TextBox 4`，均为 `cdr:sp`。后者从 (0.1028, 0.05882) 到 (0.35514, 0.17647)，只有空段落。
2. 按 [#207 的 XML 步骤](https://github.com/dream-num/ooxml-inspector/issues/207) 在[图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-sheet.xlsx)的副本加入关系和绘图。原件没有引用，副本中 `xl/charts/chart1.xml` 的 `rId1` 指向 `xl/drawings/drawing2.xml`，相对锚点从 (0.1, 0.1) 到 (0.4, 0.2)，形状 ID 2、名称 `Note`、文字 `Review total`。两份工作表的顶层对象均为一个图形框、零个普通形状。

两个目标 XML 均通过 Part 4 的 `dml-chart.xsd` 校验。

## 未实测范围

Office 窗口不可用，未实测应用重存、Strict 原生写出、兼容分支选择或渲染。
