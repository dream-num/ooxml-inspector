# 时间线声明与关系类型

两份公开工作簿的时间线关系均使用 `2011` 路径和小写开头的名称，MS-XLSX 则给出 `2010` 路径和大写开头的名称。两组关系的宿主和目标根元素一致。

## MS-XLSX 的部件与宿主

以下关系类型均以 `http://schemas.microsoft.com/office/` 开头。[§2.1.7](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/29a0f58c-d942-4641-8ed0-4f02010326f2) 和 [§2.1.8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bde74e41-9603-4a13-989b-d778c33b941d) 要求显式内部关系。[§5.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e42bbfd7-2a3d-4308-a4f3-30313fc506b9) 定义的 x15 命名空间为 `http://schemas.microsoft.com/office/spreadsheetml/2010/11/main`。该扩展没有单独的 Strict 版本。

| 宿主与目标根元素 | 规范中的后缀 | 两份文件中的后缀 |
| --- | --- | --- |
| 工作簿 → `timelineCacheDefinition` | `2010/relationships/TimelineCache` | `2011/relationships/timelineCache` |
| 工作表 → `timelines` | `2010/relationships/Timeline` | `2011/relationships/timeline` |

| 宿主扩展 | URI | 内容 |
| --- | --- | --- |
| 工作簿（[§2.2.4.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e29966e2-5baa-4fcf-84c9-082025e1be13)） | `{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}` | `timelineCacheRefs` 下的 `timelineCacheRef` |
| 工作簿（同上） | `{A2CB5862-8E78-49C6-8D9D-AF26E26ADB89}` | `timelineCachePivotCaches` 采用 SpreadsheetML 的 `CT_PivotCaches`，子项为 `pivotCache` |
| 工作表（[§2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627)） | `{7E03D99C-DC04-49D9-9315-930204A7B6E9}` | `timelineRefs` 下的 `timelineRef` |
| 透视缓存定义（[§2.2.4.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e5333e58-90f1-4f3e-8a80-399ea0a07f78)） | `{5DA0FC9A-693D-419C-AD59-312A39285967}` | `timelinePivotCacheDefinition` 的布尔属性 `timelineData` 可省略，默认假 |

[§2.6.98](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2f821c30-252d-4507-b392-96ab558788c8) 至 [§2.6.101](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ab8556be-99df-4a24-b74c-4499a4046821) 的两个引用列表均要求每项带 `r:id`。XSD 均为一到多项，正文要求工作表恰好引用一份视图部件。[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §22.8.2.1 和两版关系引用 XSD 将关系 ID 定义为字符串。两版 SpreadsheetML XSD 均要求 `pivotCache` 有无符号整数 `cacheId` 和关系 ID。

## 视图与缓存

- [§2.6.110](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/696e862c-e15d-4c9e-bf9e-45e60b5c030c)、[§2.6.111](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0d578770-103b-4d74-8920-6636997b6424) 规定视图至少一条。名称、缓存名、显示与选择级别必填。两种级别的 XSD 类型均为无符号整数，正文只列出 0 年、1 季、2 月、3 日。四个显示开关默认真。标题、滚动位置、样式和末尾扩展都可省略。名称在工作簿内忽略大小写唯一，长度为 1 到 32767。显式标题至少有一个字符。两者在 XSD 中均为 ST_Xstring，没有最短长度限制。视图与缓存各自的 `xr10:uid` 均可省略，同类实例若有一项声明则应全部声明且互异。
- [§2.6.112](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f45ff6ef-fb62-4e19-8e8c-822e3be9ef75)、[§2.6.113](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e12b9031-b9c1-4ddb-85c3-f9ca303447de) 和 [§2.6.114](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c4d5b4aa-8ca5-4ff9-886e-d85d4ac83954) 要求缓存名称和来源名。依次可有透视表列表、必填状态、可选筛选及可选扩展。透视表列表至少一项，禁止重复，每项要求 `tabId` 和名称。非工作表透视表使用 4294967295。
- [§2.6.115](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2d33e56b-5e62-4cf1-8b6b-63221b99c64c)、[§2.6.116](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aa9bf132-1afa-4ce9-b3d2-e6dc00e48fde) 规定状态先有可选选区，再有必填边界，最后可有扩展。两种范围都要求起止时间，和滚动位置一样使用 [XML Schema dateTime](https://www.w3.org/TR/xmlschema-2/#dateTime)。最小刷新版本、上次刷新版本、透视缓存 ID 和 `ST_PivotFilterType` 必填，连续区间开关默认真。
- [§2.6.112](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f45ff6ef-fb62-4e19-8e8c-822e3be9ef75) 排除在 `dateBetween`、`dateEqual`、`unknown` 时声明 `timelinePivotFilter`。[§2.6.118](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b133959e-cc5d-405d-8da1-3a26a9f761e6) 要求该筛选有字段索引和 ID，整日开关默认假，名称与说明可省略。可选的 `autoFilter` 元素属于 x15，其内容采用 SpreadsheetML 的 `CT_AutoFilter`。
- [§5.7](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c4febed7-8f37-443b-b83d-668ffd09d082) 与 [§2.6.139](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c6a9c49f-16f9-4311-9926-3708685cafd8) 规定图框的 `timeslicer` 位于 `http://schemas.microsoft.com/office/drawing/2012/timeslicer`，要求字符串名称，可有一份 DrawingML 扩展列表。名称须与工作表上的时间线视图匹配。

§5.3 的 `CT_TimelineCacheDefinition` 在 `state` 之后允许零或一个 `timelinePivotFilter`，XSD 未按状态中的筛选类型限制其出现。

## 公开文件静态核对

解压 Ablebits 和 ExcelInsider 发布的时间线示例，按宿主的关系文件定位部件。未据文件属性推断生成软件和版本。

- Ablebits 样张（SHA-256 前 16 位 `af1f58018ec8a0a1`）按顺序引用 `NativeTimeline_Date` 和 `NativeTimeline_Date112`，分别列出两张和一张透视表。第三张工作表的视图 `Date 6` 引用第二个缓存，第四张表的视图 `Date` 引用第一个。两者均声明级别 2，缓存筛选类型均为 `dateBetween`。
- ExcelInsider 样张（SHA-256 前 16 位 `cc3e3b10264f6953`）中，视图 `Due Date` 的两个级别均为 3，滚动位置为 2025 年 4 月 9 日，选区从 4 月 10 日到 20 日。图框的 `mc:Choice` 使用 `Requires="tsle"`，其 `timeslicer` 与视图同名。

## 未实测范围

缺少含时间线缓存的原生脱敏母本。仅将带筛选声明的缓存状态分别改为 `dateBetween`、`dateEqual`、`unknown` 后的打开提示与重存结果未实测。

本机 Excel 受其他工作簿模态窗口限制。未实测原生写出、打开和重存，亦未验证 Strict 写出、规范中的 2010 关系、多重工作表引用、空名称、空标题、超出正文的级别、透视缓存附加扩展、内嵌筛选及损坏输入的修复行为。
