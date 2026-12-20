# 透视缓存的刷新特性

Excel for Mac 重存的月份分组样张在 `cacheVersionInfo` 中写入了上次刷新使用的特性 `Autorefresh`，同时省略了缓存根元素的 `refreshOnLoad`。前者描述上一次刷新，后者控制打开时刷新。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.10.1.67、§18.2.10、§18.2.7 及 Strict、Transitional 的 `sml.xsd` 均允许在缓存定义末尾声明一个可选的 `extLst`。列表中可有多个 `ext`，每个 `ext` 的 `uri` 为可选的 `xsd:token`，内容为一个扩展元素。

[MS-XLSX §2.4.95](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6bef1cb8-243b-4deb-ad35-03867b503094)、[§2.6.225](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/83b3bf0e-416e-41d0-94f7-bf6abd20bf9f) 与 [§5.32](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ce4604c1-dd30-452c-9fc1-630dc4012961) 将 `cacheVersionInfo` 及其子元素置于 `http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo`。先列刷新所需的 `requiredFeature`，再列上次刷新使用的 `lastRefreshFeature`。两者均可出现零到多次，类型为 `xsd:string`，未指定枚举、默认值或唯一性约束。

**规范未说明**。[§2.2.4.6 的缓存定义扩展表](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e5333e58-90f1-4f3e-8a80-399ea0a07f78)未列出这一项。下文的扩展 URI 来自文件。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 边界输入读取与重存

复核[月份步长实验](pivot-field-groups.md#边界输入读取与重存)保存的两份文件，读取 `xl/pivotCache/pivotCacheDefinition1.xml`。[母本](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-groups-calendar.xlsx)声明 `refreshOnLoad="1"`，没有 `cacheVersionInfo`。

在母本中关闭打开时刷新并将月份步长改为 `032768` 后，[重存件](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/pivot-group-interval.xlsx)省略 `refreshOnLoad`。在 `x14:pivotCacheDefinition` 与 `xlpdsc:dataSourceClean` 对应的两条扩展之间，新增了 URI 为 `{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}` 的扩展。`xxpvi:cacheVersionInfo` 中只有一条 `xxpvi:lastRefreshFeature`，文本为 `Autorefresh`。两项输入同时变化，无法单独归因。

## 未实测范围

本次仅核对已有文件。桌面 Excel 有其他工作簿的模态窗口，未对特性名称、顺序、空值或损坏输入做单变量重存。未实测 `requiredFeature` 的原生写出、Strict 写出、其他平台或刷新行为。
