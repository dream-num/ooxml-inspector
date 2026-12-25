# 透视表的 OLAP 层次和行列引用

微软零售分析样张的透视表定义包含 90 条层次声明，行轴只引用了 7 和 16，列轴只引用了 19。层次列表与轴上引用分别计数。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.15–16、55–57、59、71–73、82–83 以及 Part 1、Part 4 的 `sml.xsd` 给出如下结构。Strict 和 Transitional 主命名空间不同，以下结构、属性类型及默认值一致。

| 位置 | 声明 |
| --- | --- |
| `pivotHierarchies` | 在 `chartFormats` 之后、`pivotTableStyleInfo` 之前可出现一次，至少含一个 `pivotHierarchy`。§18.10.1.71 示例声明计数 3，实际列出 4 项 |
| `pivotHierarchy` | 依次为可选的 `mps`、任意多组 `members`、可选的 `extLst`。标题 `caption` 为可选的 `ST_Xstring` |
| `mps` | 至少有一个 `mp`。必填无符号字段索引 `field`，可选 `name`、无符号的 `level`、`nameLen`、`pPos`、`pLen`。三个显示开关 `showCell`、`showTip`、`showAsCaption` 默认假 |
| `members` | 可选无符号 `level`，至少有一个 `member`。成员名称必填，和成员属性名称一样使用 `ST_Xstring` |
| `rowHierarchiesUsage`、`colHierarchiesUsage` | `filters` 之后、根扩展之前依次可出现一次。各至少含一个对应轴的 `rowHierarchyUsage` 或 `colHierarchyUsage`。必填 `hierarchyUsage` 为有符号 32 位整数，§18.10.1.15 的列轴示例包含 -2 |

各列表的 `count` 均为可选的无符号整数。层次上的布尔属性全部可选。`showInFieldList`、`dragToRow`、`dragToCol`、`dragToPage` 和 `dragOff` 默认真。`outline`、`multipleItemSelectionAllowed`、`subtotalTop`、`dragToData` 和 `includeNewItemsInFilter` 默认假。[Microsoft Support 字段列表说明](https://support.microsoft.com/en-us/excel/get-started/use-the-field-list-to-arrange-fields-in-a-pivottable)介绍了在行、列等区域安排字段的操作。

### Office 补充约束

- MS-OI29500 [§2.1.774](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/1bef1665-e5ea-43e6-aa80-6382ef735c9f)、[§2.1.775](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/29bfbcf8-11e6-4151-a3b3-abb4825c9160) 和 [§2.1.786](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/70f0f8e6-ea97-4c19-a60c-296040c6245b) 指出，成员可能代表包含项，也可能代表排除项。层次的 `includeNewItemsInFilter` 为真时表示排除列出的项，与标准正文的解释有差异。省略组的 `level` 时成员可来自不同级别。Office 的标题上限为 65535 个字符，XSD 未设该上限。
- [§2.1.776](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/71f10955-d101-48ac-b9bb-4fefc73cdb96) 要求写出成员属性名称时同时提供 `nameLen`、`pPos`、`pLen`。另有与透视表创建版本、缓存字段及层级相关的限制。特殊值包括 `level="32767"` 和 `field="4294967295"`。[§2.1.785](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7deb007e-8c6e-420a-8c1f-12c46f901bad) 将层次数量与缓存层次及 KPI 数量相关联。
- [§2.1.793](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/506e2fc9-83ba-4640-99f6-ef157679b97d) 和 [§2.1.748](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/af9607e8-ee2e-46b1-b90f-57aea205bec7) 规定同一轴内不重复引用，-2 表示数据层次，其他值为有效的零基层次索引。[§2.1.747](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/751c37c0-b03a-4a0a-b471-094850b9faab) 限制列轴最多 16384 条引用，XSD 不限条数。

### x14 层次扩展

MS-XLSX [§2.2.4.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aafe627a-ed81-4c50-98ef-78084230b952) 列出的扩展 URI 原文是 `{F1805F06-0CD304483-9156-8803C3D141DF}`。[§2.4.26](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b49c7508-8193-4e7d-a299-f481d8c125a8) 给出子元素 `pivotHierarchy` 的命名空间 `http://schemas.microsoft.com/office/spreadsheetml/2009/9/main`。

[§2.6.47](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1e1a1806-b12d-4121-8e19-a56224ea286f) 要求同一宿主仅有一个该扩展，且不得同时声明成员组、成员属性、标题、`multipleItemSelectionAllowed`、`outline`、`showInFieldList` 或 `subtotalTop`。正文要求 `dragOff`、`dragToCol`、`dragToPage`、`dragToRow` 为假，`dragToData`、`includeNewItemsInFilter` 和扩展的 `ignore` 为真，另有数据字段与缓存字段的关联限制。宿主的 XSD 只给出上表所述的可选布尔属性和默认值，扩展的 XSD 将 `ignore` 定义为可选布尔值，默认假。

两版 XSD 对 `mp` 的名称和三个位置属性分别标为可选。宿主的成员组、成员属性及显示属性与扩展列表之间也没有 XSD 互斥约束。

## 公开文件核对

解压微软公开的 [Retail Analysis Sample-no-PV.xlsx](https://github.com/microsoft/powerbi-desktop-samples/blob/main/powerbi-service-samples/Retail%20Analysis%20Sample-no-PV.xlsx)，检查 `xl/pivotTables/pivotTable1.xml`。未连接外部数据源。

- 90 条层次中，47 条只声明 `dragToData="1"`，41 条还把行、列和页拖放设为假，另 2 条关闭行、列、页拖放和 `dragOff`。没有成员组、成员属性或层次扩展。
- 行轴声明计数 2，依次为 7、16。列轴声明计数 1，值为 19。
- 对照 Mac Excel 16.115.3（16.115.26112915）[原生三表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/pivot-cache-references.xlsx)，三张普通透视表均省略上述三个容器。

## 未实测范围

离线边界包括保留 `mp` 的 `field` 和 `name` 而省略三个位置属性，以及向已有成员或标题的宿主添加上述 x14 扩展。这些组合在桌面 Excel 中的打开提示与重存结果未实测。缺少可脱离外部连接复现相应 OLAP 声明的脱敏母本，未访问数据源。

公开文件的生成环境未知。本机 Excel 仍有其他工作簿的模态窗口，未实测 OLAP 原生制样和重存、空列表、成员属性、重复引用、x14 扩展、版本相关限制以及 Office 的数值与长度边界。Strict 原生写出及其他平台未实测。
