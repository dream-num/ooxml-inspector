# 富值的数据、结构、类型与属性关系

Excel for Mac 的错误值样张通过工作簿关系直接指向数据、结构和类型三个部件。MS-XLSX 描述了逐级指向这些部件的路径。两者的关系来源不同，元素名称和关系类型相同。

## 规范

以下条款均出自 MS-XLSX。前三种关系类型的前缀为 `http://schemas.microsoft.com/office/2017/06/relationships/`，第四种为 `http://schemas.microsoft.com/office/2022/10/relationships/`。

| 部件 | 规范中的关系来源 | 类型末段 | 根元素 |
| --- | --- | --- | --- |
| 数据（[§2.1.10](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/896934fd-8df7-43f4-b154-2d39371c270d)） | 元数据 | `rdRichValue` | `rvData` |
| 结构（[§2.1.11](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d90f6d91-d868-4b94-9d26-ec3b1492cec6)） | 富值数据 | `rdRichValueStructure` | `rvStructures` |
| 类型（[§2.1.16](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d213b66-3196-4516-b63c-eef80d926f4a)） | 可由富值结构指向 | `rdRichValueTypes` | `rvTypesInfo` |
| 属性关系（[§2.1.21](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/538fba50-f966-4ee4-9246-db304016e074)） | 富值数据 | `richValueRel` | `richValueRels` |

### 数据和结构

[§5.21](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9058338f-cf3b-4a7b-8f84-622e180eacc5) 使用 `http://schemas.microsoft.com/office/spreadsheetml/2017/richdata`。两个根元素都要求无符号整数 `count`，XSD 允许零到多条记录，末尾可有一份 `extLst`。[§2.6.177](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4b53ebef-f1fc-4521-b788-47a5e347d66c) 和 [§2.6.181](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b12b8314-fe2a-4a5e-8117-7b83b6bcb5d2) 还要求计数等于记录数且不超过 2147483647。

- [§2.6.175](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b8d7927a-79b4-4f2c-b76b-3a6e9cd7ad40)、[§2.6.178](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/56b98662-f6e0-4e78-8649-7ec216b10680) 和 [§2.6.198](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/80ad02f0-01ed-4145-9b3a-9732db22eba8) 规定 `rv` 的无符号结构索引 `s` 必填。先有零或一个回退值 `fb`，再有至少一个 `v`。`fb` 的正文是字符串，类型 `t` 可为 `b`、`n`、`e`、`s`，默认 `n`（[§2.7.34](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/46096203-87f2-48f5-84ff-bf80d6ba8511)）。`v` 的正文是 `ST_Xstring`。值与结构键按位置对应，实际含义取决于键类型。
- [§2.6.180](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/7dfa3a06-e4c8-4aa8-acd5-359a16cb3dbc) 和 [§2.6.163](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/a6955ad1-aef8-4ea2-b754-909220e4439e) 规定结构 `s` 的类型名 `t` 是必填字符串，至少有一个键 `k`。键名 `n` 是必填的 `ST_Xstring`，正文要求同一结构内忽略大小写唯一，最长 255 字符。键类型 `t` 的值域是 `d`、`i`、`b`、`e`、`s`、`r`、`a` 和 `spb`，默认 `d`（[§2.7.35](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/84e6b009-43e5-43dd-80b0-556d593bc698)）。

### 类型与属性关系

[§5.20](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/71491664-45c9-427a-b1d8-69dc70a1dd07) 使用 `http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2`。[§2.6.187](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6b2ed0e0-75bc-4118-ad12-327520402707)、[§2.6.179](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4b181b90-33d6-4c35-a62b-ceacf6681027) 和 [§2.6.182](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/0a1cee9c-0c74-4d92-ad26-74c3585f6e5e) 依次允许一份可选的 `global`、`types` 和 `extLst`。`types` 可含零到多个 `type`，每个都有必填字符串 `name`，正文限长 255 字符。全局声明和单个类型均可先后声明 `keyFlags` 与 `extLst`，各最多一次。[§2.6.183](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/97203575-1551-4115-8aba-b4c9602a9cb9)、[§2.6.184](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b7e8ddd6-91dc-4891-a3f2-d63902bc60fa) 和 [§2.6.185](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d965952f-cd29-4165-aafc-1ca992cbe095) 要求 `keyFlags` 至少有一个 `key`，每个键至少有一条 `flag`。两者均要求字符串名称，标志还要求布尔属性 `value`。

[§5.35](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/56bafcc4-1ae8-4894-a86c-1e92f165a3c5) 使用 `http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel`。[§2.6.242](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5bbff086-f47d-4137-936b-8fe49ada3832) 和 [§2.6.241](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e8999a72-164a-40c7-becb-3f8cbf2c9090) 允许零到多个 `rel`，之后可有一份 `extLst`。每条 `rel` 必须声明 `r:id`。ISO/IEC 29500-1 §22.8.2.1 与两版 `shared-relationshipReference.xsd` 将 `ST_RelationshipId` 定义为字符串，未设最短长度。[MS-OI29500 §2.1.1741](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/1f66e1f2-ad2a-4cee-8efc-e563dca56a03) 记载 Office 按 XML Schema ID 限制，最长 255 字符。以上扩展使用各自命名空间，未分别定义 Strict 与 Transitional 版本。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

复核[数组与模拟运算表样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/arrays-and-data-tables.xlsx)和[制样记录](worksheet/formulas.md)。`xl/_rels/workbook.xml.rels` 直接列出前三种关系。解压对应目标后可见以下内容。

| 文件 | 声明 |
| --- | --- |
| `rdrichvalue.xml` | 一个 `rv`，`s="0"`，四个值依次为 `0`、`8`、`2`、`1`，未声明回退值 |
| `rdrichvaluestructure.xml` | 一个 `_error` 结构，键依次为 `colOffset`、`errorType`、`rwOffset` 和 `subType`，均为 `i` |
| `rdRichValueTypes.xml` | 全局声明包含十个键，没有 `types`。第一个键为 `_Self`，第一个标志为 `ExcludeFromFile`，值为 `1` |

## 第三方生成

用 XlsxWriter 3.2.9 的 `embed_image` 在 A1 和 B2 插入同一张 PNG 后关闭工作簿。四种关系都位于工作簿。数据部件只有一条记录，值为 `0` 和 `5`。结构名为 `_localImage`，两个键分别为 `_rvRel:LocalImageIdentifier` 和 `CalcOrigin`。`richValueRel.xml` 只有一条 `rel`，关系 ID 为 `rId1`。

## 公开文件复核

解压 EPPlus 测试集中的 [RichData.xlsx](https://raw.githubusercontent.com/EPPlusSoftware/EPPlus/8049ef33589c658ec00036b6892101581cbef8d3/src/EPPlusTest/Workbooks/RichData.xlsx) 和 [RichDataPreserveError1.xlsx](https://raw.githubusercontent.com/EPPlusSoftware/EPPlus/8049ef33589c658ec00036b6892101581cbef8d3/src/EPPlusTest/Workbooks/RichDataPreserveError1.xlsx)。前者有 4 条富值、3 条结构，类型部件只声明全局标志。后者有 267 条富值、18 条结构和 6 个单独声明的类型。文件来源不能证明生成软件或版本。

## 未实测范围

本机 Excel 受其他工作簿模态窗口限制，未实测本地图片的原生写出、逐级关系、回退值、单类型标志的原生写出、空关系 ID、非 ASCII 键名的大小写比较、名称与计数边界、冲突目标及损坏输入的打开与重存。Strict 原生写出和其他平台未实测。
