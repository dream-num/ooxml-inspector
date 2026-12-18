# 切片器和时间线样式

即使没有插入切片器或时间线，Excel 也可能在样式表中写出两类默认样式名。同一工作簿中的切片器视图可以指定另一个样式名。

## 规范

[MS-XLSX §2.2.4.9](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d8afb021-974d-403a-84de-21af334d3d1d) 通过 [样式表](overview.md) 根级 `extLst/ext` 的 URI 区分以下四个扩展。x14 对应 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`，x15 对应 `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main`。扩展的定义未按宿主的 Strict 或 Transitional 命名空间分列。

| 载荷与条款 | 扩展 URI | 内容 |
| --- | --- | --- |
| [x14:slicerStyles §2.6.51](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/96cced63-cce7-42b3-af30-4168cc322c29) | `{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}` | 必填 `defaultSlicerStyle`，零到多个 `slicerStyle` |
| [x15:timelineStyles §2.6.105](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ca8bb0ae-143a-4747-b787-51044f8f67cf) | `{9260A510-F301-46a8-8635-F512D64BE5F5}` | 必填 `defaultTimelineStyle`，零到多个 `timelineStyle` |
| [x14:dxfs §2.4.24](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/fc75d7f6-42f3-4297-b55e-05f518059cf6) | `{46F421CA-312F-682F-3DD2-61675219B42D}` | 切片器样式元素引用的差量格式 |
| [x15:dxfs §2.4.55](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c7d75864-4136-4604-99cb-52937e143a68) | `{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}` | 时间线样式元素引用的差量格式 |

[切片器样式 §2.6.44](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f58e45aa-f570-456c-b087-10b48fce4878)与[时间线样式 §2.6.107](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8c0bb52e-a923-4213-abcb-98e028d21ea6)都要求 `name` 在同类自定义样式中唯一，引用同名且 `pivot` 和 `table` 均为假的[表样式](dxfs-table-styles.md)。默认名称及自定义名称在 XSD 中均为必填 `xsd:string`，正文另限长度为 1 至 255 个字符。

每个样式可省略或声明一个元素容器。[slicerStyleElements §2.6.52](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7356c6de-5c87-42e7-83d6-90772f2ed5e1) 与 [timelineStyleElements §2.6.106](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7604575a-e998-42d1-86bb-7486d94943a5) 各要求至少一个对应的子元素。

[slicerStyleElement §2.6.45](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b005a2aa-3157-442f-bec6-bfe0186e1359) 与 [timelineStyleElement §2.6.108](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/79d1e43b-5b1a-49e1-957c-50b49ff9a2e8) 的 `type` 必填且在同一容器中唯一。切片器有[八种项目状态](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e4cb15be-9205-493e-9364-5290a65f3d79)，时间线有[七种部件类型](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3528c9e5-f21b-4c25-ace1-feb190ef8286)。可选的 `dxfId` 为从零开始的无符号整数索引，分别指向上表中的两份差量格式集合。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

[字体样张](../../../../packages/xlsx/tests/fixtures/excel-native/styles/fonts.xlsx)未包含切片器视图，[表格切片器样张](../../../../packages/xlsx/tests/fixtures/excel-native/workbook/slicers-table.xlsx)包含一个视图。二者的 `xl/styles.xml` 都依次写出 `defaultSlicerStyle="SlicerStyleLight1"` 和 `defaultTimelineStyle="TimeSlicerStyleLight1"`，没有自定义样式。URI 中的 `43e5` 与 `46a8` 均为小写。

### 边界输入读取与重存

- 在[切片器显示属性重存样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/slicers-display.xlsx)中，[Product 视图](../slicers.md)的 `style` 为 `SlicerStyleDark1`。样式表仍声明 `SlicerStyleLight1`。
- 用 Excel 新建仅在 A1 写入数字 7 的单表工作簿。直接重存时上述两个默认样式名均保持不变。用 openpyxl 3.1.3 读取并另存该输入后，样式表不再包含这两项扩展。再用 Excel 重存该副本，两项扩展及默认名称重新出现。
- 在字体样张副本中同时增加两个表样式、对应的切片器和时间线自定义样式，以及各自的扩展差量格式。Excel 打开时提示部分内容有问题并询问是否恢复。选择“否”。该组合输入没有得到重存结果，无法定位是哪一处声明或组合触发了提示。

## 未实测范围

未实测有效自定义样式的原生写出与重存、名称长度边界、样式渲染、原生 Strict 文件、Windows、网页版及其他 Excel 版本。
