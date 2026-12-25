# 透视图的扩展来源

图表根可以直接声明 `c:pivotSource`，也可以通过扩展保存来源。扩展里的名称可能不带工作表分隔符，透视选项也可能单独出现。

## 规范

[MS-ODRAWXML §2.2.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/1412a3ef-0c28-46f3-aa69-5d80813e059f) 为图表根的 `c15:pivotSource` 分配 URI `{723BEF56-08C2-4564-9609-F4CBC75E7E54}`。§2.6.1.21 将其限定于不在工作表上的透视表。§5.13 的 XSD 将该元素声明为 `c:CT_PivotSource`。

- `c15` 对应 `http://schemas.microsoft.com/office/drawing/2012/chart`，导入的 `c` 对应 `http://schemas.openxmlformats.org/drawingml/2006/chart`。
- [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.144 与 Part 4 的 `dml-chart.xsd` 规定，`CT_PivotSource` 依次要求一个 `name`、一个 `fmtId`，再允许零到多个 `extLst`。`name` 为字符串，`fmtId/@val` 为必填无符号整数，范围 0 至 4294967295。

## 对照输入

在 macOS 27.2.1 上使用 Python 3.9.6、zipfile 和 lxml 只改写[透视图样张](../../../packages/xlsx/tests/fixtures/excel-native/drawing/pivot-chart-formats.xlsx)的 `xl/charts/chart1.xml`。[原生样张记录](pivot-chart-formats.md)说明了文件来源。

保留原件，另在副本中移除直接的 `c:pivotSource`，在图表根的 `c:extLst` 末尾插入以下扩展。问题报告 #265 使用 `c15` 命名空间的子元素，与 §5.13 导入的 `c` 不同。

```xml
<c:ext uri="{723BEF56-08C2-4564-9609-F4CBC75E7E54}"
       xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">
  <c15:pivotSource>
    <c15:name>[pivot-chart-formats.xlsx]数据透视表1</c15:name>
    <c15:fmtId val="0"/>
  </c15:pivotSource>
  <c15:pivotOptions>
    <c15:dropZoneFilter val="1"/>
    <c15:dropZoneCategories val="1"/>
    <c15:dropZoneData val="1"/>
    <c15:dropZonesVisible val="1"/>
  </c15:pivotOptions>
</c:ext>
```

再分别生成两份对照，一份仅将 `name`、`fmtId` 改用 `c`，一份移除整个 `c15:pivotSource`。解包检查，原件直接来源为 `[pivot-chart-formats.xlsx]Sales!数据透视表1`，格式 ID 为 0。两个含扩展来源的副本均不带 `Sales!`，仅有选项的副本不含来源。

## 未实测范围

Office 测试副本打开超时，无法访问 Excel 窗口。三个副本均为合成输入，未实测原生扩展写出或重存，也未构造非工作表透视表或验证来源解析。
