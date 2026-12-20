# 富值数组、辅助属性包、富值样式和网络图片

微软规范把五种辅助部件分两层挂在富值数据之下。公开样张把这五条关系都写在工作簿上。网络图片声明可以只有地址而没有图片引用。

## 规范

[MS-XLSX §5.20](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/71491664-45c9-427a-b1d8-69dc70a1dd07) 的数组、辅助属性包和富值样式使用 `http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2`。关系类型以 `http://schemas.microsoft.com/office/2017/06/relationships/` 开头。[§5.28](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1dc262ba-8b45-4611-b6fb-ce1b04a561e0) 的网络图片使用 `http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage`，关系前缀为 `http://schemas.microsoft.com/office/2020/07/relationships/`。

| 部件 | 关系来源 | 关系末段 | 根元素 |
| --- | --- | --- | --- |
| [数组 §2.1.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/53fe3b74-080d-4a70-b578-c3d7e2df6c4a) | 富值数据 | `rdArray` | `arrayData` |
| [辅助属性包 §2.1.14](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f2242845-5252-4a95-82de-a71a0110bdb9) | 富值数据 | `rdSupportingPropertyBag` | `supportingPropertyBags` |
| [结构表 §2.1.15](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/f8960ea7-5c9d-4126-90bf-3a115f380de5) | 辅助属性包 | `rdSupportingPropertyBagStructure` | `spbStructures` |
| [富值样式 §2.1.13](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/a7ffcfda-157f-4a62-8679-5de74e306c5a) | 辅助属性包 | `richStyles` | `richStyleSheet` |
| [网络图片 §2.1.20](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4f3a80fd-1776-407f-8807-2497a4692dea) | 富值数据 | `rdRichValueWebImage` | `webImagesSrd` |

- [数组集合 §2.6.158](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/588d1e0e-d3ae-40ca-9fd1-2f172f050b09) 要求计数与条目数一致且不超过 2147483647。[数组 §2.6.157](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/17c61c05-de45-4485-b0b9-9337b6b2fe6b) 的行数必填，列数默认 1，至少有一个值，值数等于行数乘列数。正文的上限分别为 1048576 和 16384。XSD 对计数、行列数都只限定无符号整数。每个值是 `ST_Xstring`，[类型 §2.7.32](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1b142425-0abb-4220-86cc-aa5cde3f87a5) 默认 `d`。数组和富值引用另有前向位置约束。
- [辅助属性包 §2.6.194](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8080ca5b-babd-4fde-96f3-03ba7006de22) 先写可选的[数组表 §2.6.190](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1ad8d1b5-16d4-4071-b93e-35c25abe36a2)，再写必需的[数据表 §2.6.192](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c2ae1a7e-0d22-4712-8986-1f402c8419ed)。各表和[数组项集合 §2.6.189](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b3b9264e-7566-4655-a5a5-c825c53dae11)都有必填计数，正文要求与实际数量相等。每个[包 §2.6.188](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1e24d4a8-d93f-48e7-9370-e7f79af427df)用 `s` 指定零基结构索引，至少写一个值。[结构表 §2.6.196](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2a4f5d8f-8dca-4458-a5cf-2455510e5d2f) 也要求计数与实际数量一致。每个结构至少包含一个[键 §2.6.193](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0937b5a8-4134-4099-8a78-4ab1459974f8)，键名区分大小写且结构内唯一。[键类型 §2.7.37](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b1304d86-bb2f-4c22-a622-87c5491a0b96)允许引用辅助属性包和数组，[数组值类型 §2.7.36](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bcdba6bd-1f5e-4ce1-9854-155d168e7964)不能引用数组。两者默认均为 `d`。
- [富值样式表 §2.6.173](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/43e346e0-d854-48c3-9fd6-b0f70300b408) 依次允许差量格式、属性列表、样式列表与扩展。属性与样式列表一旦出现均非空。[属性 §2.6.168](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c2a904f5-1e46-4f58-8f9f-eb245df5ce79)要求 `ST_Xstring` 名称和[类型 §2.7.33](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/88a6da0a-b158-42ca-863d-4f4979104977)。[样式 §2.6.170](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/c803b251-e315-4140-845c-cd679b6e98ba)可声明 `dxfid`，每个[属性值 §2.6.171](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/dc01de23-338b-4f3c-a358-6c754b95cf84)带一个必需的无符号索引 `i`，值为普通字符串。差量格式见 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.8.14–15。
- [网络图片条目 §2.6.217](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0bbd3612-e1b2-41ef-9ce7-241d4a969b57) 依次包含必需的 `address`、可选的 `moreImagesAddress` 与 `blip`，每项均要求[关系 ID §2.6.218](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/857bb42c-e081-4e0a-aaab-1f351b6b5f63)。Strict 与 Transitional 的 SpreadsheetML 和文档关系命名空间不同，微软扩展命名空间相同。

## 公开文件核对

解压[富值样张记录](./rich-values.md#公开文件复核)中含 267 条富值的文件。工作簿关系表直接列出上述五个目标。文件含 12 个数组，均省略列数，第七个数组有 46 行和 46 个值。辅助属性包部件有 8 个数组和 73 个包，独立结构表含 26 个结构。样式部件有 7 个差量格式、3 个属性和 17 条样式。6 个网络图片条目都写出两个地址，其中 3 个写出 `blip`。另一个含 4 条富值的文件没有这五个部件。

## 未实测范围

公开文件的生成版本未知。桌面会话锁屏，未实测 Excel 原生写出和重存、Strict、逐级关系、多列数组、计数和维度边界或非法输入。未访问图片地址。
