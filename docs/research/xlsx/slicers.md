# 切片器视图

在含有两个切片器的透视表样张中，Excel 将两个视图写入同一份文件。原生视图省略了列数和标题开关。修改这些属性后重存，Excel 保留了两列和隐藏标题的设置。

## 规范

[MS-XLSX §2.1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bfeb551b-f590-4f68-aa8d-9edd824acefc) 规定工作表通过显式关系 `http://schemas.microsoft.com/office/2007/relationships/slicer` 指向视图文件。工作表中的声明见[切片器引用](slicer-references.md)。

[§5.4 x14 Schema](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a377581-c743-4ace-bfcd-22f359e70165) 规定根元素 `x14:slicers` 至少包含一个 `x14:slicer`。每个视图最多有一个 `x14:extLst`。按 [§2.6.68 CT_Slicer](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/03ec9cc4-ffa9-4646-b4a8-8343bbe076d0)，各属性约束如下。

- 必填的 `name` 长度为 1 至 32767 个字符，在工作簿内不区分大小写且唯一。`cache` 指向缓存名称。`rowHeight` 是以 EMU 为单位的无符号整数。这三项都必须出现。
- `caption` 出现时非空。`columnCount` 取 1 至 20000，默认为 1。`showCaption` 默认为真，`lockedPosition` 默认为假。`startItem` 和 `level` 默认为 0，只有 OLAP 数据源才允许声明 `level`。`style` 引用内建或工作簿中声明的切片器样式。
- 如果一个视图声明了 `xr10:uid`，所有视图都须声明且值互异。`xr10` 对应 `http://schemas.microsoft.com/office/spreadsheetml/2016/revision10`。

## Excel for Mac 16.115.3（16.115.26112915，中文）实测

### 原生写出

按[原生制样步骤](slicer-references.md#原生写出)插入切片器。[透视表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-pivot.xlsx) 的 `xl/slicers/slicer1.xml` 按顺序声明 Region 和 Product，均带有不同的 UID，`rowHeight` 均为 230716。两者均省略 `columnCount` 和 `showCaption`。[表格样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-table.xlsx) 只声明 Product。

### 边界输入读取与重存

在透视表中隐藏 Product 字段的 Coffee 项，另存副本。修改视图文件中 Product 的六个属性后用 Excel 打开。对象模型读到两个形状，透视表总计为 5。[重存文件](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/slicers-display.xlsx) 保留了 `caption="Filter by item"`、`columnCount="2"`、`showCaption="0"`、`lockedPosition="1"`、`style="SlicerStyleDark1"`，省略了显式默认值 `startItem="0"`。脱敏后再重存，视图 XML 字节相同。

## 未实测范围

Windows、Web、Strict 原生写出、OLAP 层级、超限列数修复、界面样式和锁定操作均未实测。
