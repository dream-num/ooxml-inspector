# 富值与单元格内的本地图片

Excel for Mac 重存本地图片时，单元格保留 `t="e"` 和 `#VALUE!`，用一基 `vm` 指向值元数据。图片标识键 `_rvRel:LocalImageIdentifier` 显式写为 `t="i"`，其值从 0 开始选取图片关系表中的 `rel`。图片索引越界可无提示打开并读到 `#FIELD!`，对应关系 ID 悬空则提示修复。

## 规范

下表列出 MS-XLSX 的部件关系。前三种关系类型的前缀为 `http://schemas.microsoft.com/office/2017/06/relationships/`，第四种为 `http://schemas.microsoft.com/office/2022/10/relationships/`。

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

[§5.35](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/56bafcc4-1ae8-4894-a86c-1e92f165a3c5) 使用 `http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel`。[§2.6.242](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5bbff086-f47d-4137-936b-8fe49ada3832) 和 [§2.6.241](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e8999a72-164a-40c7-becb-3f8cbf2c9090) 允许零到多个 `rel`，之后可有一份 `extLst`。每条 `rel` 必须声明 `r:id`。[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §22.8.2.1 与两版 `shared-relationshipReference.xsd` 将 `ST_RelationshipId` 定义为字符串，未设最短长度。[MS-OI29500 §2.1.1741](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/1f66e1f2-ad2a-4cee-8efc-e563dca56a03) 记载 Office 按 XML Schema ID 限制，最长 255 字符。以上扩展使用各自命名空间，未分别定义 Strict 与 Transitional 版本。

### 单元格到富值的索引

**规范与 Excel 不一致。** [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.3.1.4 将工作表 `c/@vm` 描述为零基值元数据索引，§18.9.17 将 `valueMetadata` 定义为单元格引用的值元数据块集合。Part 1 和 Part 4 的 `sml.xsd` 均将 `CT_Cell/@vm` 声明为可选的 `unsignedInt`，默认 0。[MS-OI29500 §2.1.590 b、e](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325) 指定 Office 使用一基索引且小于 2147483648，但原文将目标集合写为 `cellMetadata`。下述图片重存件没有 `cellMetadata`，`vm` 与 `valueMetadata/bk` 的一基位置相符。

**规范明确。** ECMA-376 Part 1 §12.3.10、§18.9.1–4、§18.9.15、§18.9.17 及附录 A.2 定义了[元数据](metadata.md)的关系、块与记录。本地图片涉及的规范引用顺序如下。

1. 工作簿的 `sheetMetadata` 关系指向元数据部件。`valueMetadata/bk/rc` 的 `t` 和 `v` 均为必填无符号整数。`t` 从 1 开始选取 `metadataTypes/metadataType`，类型名为 `XLRICHVALUE` 时，`v` 从 0 开始选取同名 `futureMetadata` 下的 `bk`。
2. [MS-XLSX §2.2.4.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3dd44d53-847b-402f-a8c7-41a85024caf7) 在 `futureMetadata/extLst` 下列出扩展 `{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}`。[§2.4.76](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d54dccb6-2ecc-475d-97fe-4a9ae5d3f94e)、[§2.6.176](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/57149561-5faf-4660-95fb-140ba011990a) 与 §5.21 规定扩展子元素 `rvb` 的必填无符号整数 `i` 从 0 开始选取 `rvData/rv`。
3. §2.6.175 规定 `rv/@s` 从 0 开始选取 `rvStructures/s`。第一个 `v` 对应第一个 `k`，依此类推。`fb` 不占键位。[§2.3.6.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8c1f2a3e-2f7b-4eac-baf0-ef2173648b42) 允许额外键值对，部分功能可以用 `fb` 代替富值。

**规范与 Excel 不一致。** MS-XLSX §2.2.4.4 将扩展列在 `futureMetadata/extLst` 下，Excel 双图重存件中的实际路径为 `futureMetadata/bk/extLst/ext`，且 `uri` 中的 GUID 字母均为小写。

### 本地图片

[MS-XLSX §2.3.6.1.8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aac1e2a6-7072-4e66-b1de-f20b8bf63318) 明确规定结构名为 `_localImage`。[§2.3.6.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cb2e0fbf-091f-4357-84c5-1adacd405257) 要求带 `_rvRel` 前缀的键引用属性关系记录。[Microsoft Support](https://support.microsoft.com/en-us/excel/insert-picture-in-cell-in-excel) 说明了“置于单元格中”和添加替代文本的界面操作。

| 键名 | 键类型 | 含义 |
| --- | --- | --- |
| `_rvRel:LocalImageIdentifier` | `i`，必需 | 整数，从 0 开始选取 `richValueRels/rel`，再以其 `r:id` 在属性关系部件的出向关系中查找目标 |
| `CalcOrigin` | `i`，可选 | 创建方式。枚举中 5 为 `Standalone`，6 为 `StandaloneDecorative` |
| `Text` | `s`，可选 | 图片替代文本 |

通用键类型 `r` 在 §2.6.175 中表示对同一数据列表内更早一条富值的零基引用。省略键类型时 XSD 默认的 `d` 表示实数。两者均与图片标识要求的 `i` 不同。ECMA-376 Part 1 §15.2.14 的 Strict 图片关系类型为 `http://purl.oclc.org/ooxml/officeDocument/relationships/image`，下述 Transitional 样本使用 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`。

**规范未说明。** §5.21 的 XSD 分别约束 `v` 和 `k` 的最小数量，没有跨部件的等长约束。上述条款未规定 Excel 遇到位置无法配对、索引悬空或关系缺失时如何提示或恢复，也未规定图片单元格的 `c/v` 与 `rv/fb` 如何同步。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

复核[数组与模拟运算表样张](../../../packages/xlsx/tests/fixtures/excel-native/worksheet/arrays-and-data-tables.xlsx)和[制样记录](worksheet/formulas.md)。`xl/_rels/workbook.xml.rels` 直接列出前三种关系。解压对应目标后可见以下内容。

| 文件 | 声明 |
| --- | --- |
| `rdrichvalue.xml` | 一个 `rv`，`s="0"`，四个值依次为 `0`、`8`、`2`、`1`，未声明回退值 |
| `rdrichvaluestructure.xml` | 一个 `_error` 结构，键依次为 `colOffset`、`errorType`、`rwOffset` 和 `subType`，均为 `i` |
| `rdRichValueTypes.xml` | 全局声明包含十个键，没有 `types`。第一个键为 `_Self`，第一个标志为 `ExcludeFromFile`，值为 `1` |

## Excel for Mac 16.118.1（16.118.26121929，简体中文，zh_CN）实测

### 第三方生成与重存

用 Python 3.9、XlsxWriter 3.2.9 的 `embed_image` 在空白工作簿的 Sheet1 中嵌入 16 × 16 像素、8 位 RGB 纯色 PNG。图片用 `image_data` 传入，工作簿使用磁盘临时文件。以下三组均无修复提示。打开独立副本后，通过 AppleScript 读取单格的 `value`、`string value` 和 `formula`，将工作簿的 `saved` 设为假，原位保存并关闭。按命名空间比较重存前后的 XML，并逐字节比较图片。

| 输入 | 图片格的对象模型读数 | 输入与重存件共有的声明 |
| --- | --- | --- |
| 单图，A1 为红图，无替代文本 | `missing value`、空串、`图片` | 一个值元数据块、一条富值、一个两键结构、一条图片关系 |
| 重复图，A1、B2 为同一红图，无替代文本 | 两格同单图 | 两格均为 `vm="1"`，共用单图的记录和 PNG |
| [双图重存件](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/local-images.xlsx)，A1、B2 为同一红图，C3 为蓝图，分别设置 `description` 为 `Red square`、`Blue square` | 三格前两项同单图，`formula` 依次为 `Red square`、`Red square`、`Blue square` | 两个值元数据块、两条富值、一个三键结构、两条图片关系 |

三组图片格在 `xl/worksheets/sheet1.xml` 均为 `t="e"`、`<v>#VALUE!</v>`，没有 `f` 或 `cm`。对象模型的 `formula` 读数与单元格中保存的错误文本不同。无替代文本时，AppleScript 的 `formula` 读数依赖界面语言，本次在简体中文界面读到 `图片`。

**规范与 Excel 不一致。** [规范](#规范)定义了从元数据部件逐级指向各富值部件的关系，Excel 重存件则由工作簿直接指向元数据部件和全部四个富值部件。`xl/_rels/workbook.xml.rels` 中的五个目标均相对于 `xl/workbook.xml`。`sheetMetadata` 的类型前缀为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/`，其余四种类型见[规范](#规范)。

| 关系类型末段 | 目标 | 双图重存件的内容 |
| --- | --- | --- |
| `sheetMetadata` | `metadata.xml` | 唯一类型 `XLRICHVALUE`，`minSupportedVersion="120000"`。同名 `futureMetadata` 和 `valueMetadata` 的 `count` 均为 2 |
| `rdRichValue` | `richData/rdrichvalue.xml` | 两条 `rv` 都是 `s="0"`，均无 `fb` |
| `rdRichValueStructure` | `richData/rdrichvaluestructure.xml` | 一个 `_localImage` 结构，按顺序显式声明 `_rvRel:LocalImageIdentifier`（`i`）、`CalcOrigin`（`i`）、`Text`（`s`） |
| `rdRichValueTypes` | `richData/rdRichValueTypes.xml` | `global/keyFlags` 下十个键，无 `types` |
| `richValueRel` | `richData/richValueRel.xml` | `richValueRels/rel` 依次为 `r:id="rId1"`、`r:id="rId2"` |

双图的逐格映射如下。单图和重复图的结构只有前两个键，`rv` 为 `<rv s="0"><v>0</v><v>5</v></rv>`，没有空的第三个值。

| 单元格 | `vm` | `rc` 的 `t, v` | `xlrd:rvb/@i` | `rv` 的各个 `v` | `rel` 的零基位置 → `r:id` → `Target` |
| --- | --- | --- | --- | --- | --- |
| A1、B2 | 1 | 1, 0 | 0 | `0`、`5`、`Red square` | 0 → `rId1` → `../media/image1.png` |
| C3 | 2 | 1, 1 | 1 | `1`、`5`、`Blue square` | 1 → `rId2` → `../media/image2.png` |

`xl/richData/_rels/richValueRel.xml.rels` 中两条关系的类型都是 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`，分别解析到 `xl/media/image1.png` 和 `xl/media/image2.png`。重存件中这份关系文件先列 `rId2` 再列 `rId1`，与 `rel` 元素的顺序相反。两张 PNG 的字节均与输入相同。

### 边界输入读取与重存

以下两组合成输入分别取自双图第三方生成件的独立副本。

- 只交换两个 `rel` 元素，保留关系文件原样。Excel 无提示打开，三格读数不变。重存后 `rel` 顺序恢复为 `rId1`、`rId2`，富值和替代文本不变，`image1.png` 变为蓝图、`image2.png` 变为红图。图片跟随 `rel` 所指的关系交换。
- 只将 A1 改为 `vm="2"`，Excel 无提示打开，A1 的 `formula` 变为 `Blue square`，B2、C3 读数不变。重存时 A1、B2、C3 的 `vm` 依次为 1、2、1，富值和 PNG 均变为蓝图在前、红图在后。

下表中的合成输入分别取自上述单图第三方生成件的独立副本，每次只作一项改动。表中“提示修复”均为“发现‘…’中的部分内容有问题。是否让我们尽量尝试恢复?”，选择“否(N)”并确认无残留弹窗或副本窗口。这些输入没有读取单元格或重存。无提示样本的 A1 `value` 均为 `missing value`，下表列出另两项读数。

| 合成输入 | 打开与对象模型 | 重存结果 |
| --- | --- | --- |
| `vm="2"`，只有一个 `valueMetadata/bk` | 提示修复 | — |
| `vm="0"` 或删除 `vm`，分两次测 | 无提示，`string value`、`formula` 均为 `#VALUE!` | 仅保留 `t="e"` 和 `<v>#VALUE!</v>`，无 `vm`、元数据、富值部件或 PNG |
| 仅删除 `xl/metadata.xml`，保留关系与内容类型声明 | 提示修复 | — |
| 删除 `xl/metadata.xml` 及其工作簿关系和内容类型声明，仍保留 `vm` | 提示修复 | — |
| `rc/@t` 从 1 改为 2 | 提示修复 | — |
| `rc/@v` 从 0 改为 1 | 提示修复 | — |
| `xlrd:rvb/@i` 从 0 改为 1 | 提示修复 | — |
| `rv/@s` 从 0 改为 1 | 提示修复 | — |
| 两个键，只保留首个 `<v>0</v>` | 提示修复 | — |
| 两个键，末尾追加第三个 `<v>7</v>` | 提示修复 | — |
| 首个 `v` 从 0 改为 1，只有一个 `rel` | 无提示，两项均为 `#FIELD!` | 两次复测均改写为 `_error`，见下文 |
| 仅删除 `richValueRel.xml`，保留其关系文件 | 无提示，两项均为 `#FIELD!` | 改写为 `_error` |
| 仅把 `richValueRel.xml.rels` 中的 `Id` 改为 `rId9`，`rel` 仍引用 `rId1` | 提示修复 | — |
| 仅删除 `richValueRel.xml.rels` | 提示修复 | — |
| 仅删除 `xl/media/image1.png` | 提示修复 | — |

**需维护者确认的特殊行为。** 图片索引越界的三次打开读数相同。首次前台重存的 A1 却指向与输入无关的共享字符串，原因未确定，该次输出不作为稳定证据。两次后台复测与缺少 `richValueRel.xml` 的重存结果一致，A1 仍为 `t="e" vm="1"`、`<v>#VALUE!</v>`，保留值元数据，删除图片关系表和 PNG。唯一结构变为 `_error`，两个整数键为 `errorType` 和 `subType`，对应值为 12、3。[MS-XLSX §2.3.6.1.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1d44a793-c90a-47da-8943-08802dfad1fd) 允许可选的 `subType`，[§2.3.6.1.3.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d469f4db-4b6a-4cca-a770-31e1df8e9ffb) 要求字段错误同时有 `errorType=12` 和字符串键 `field`，实测未写 `field`。

另有两组第三方生成输入出现相同修复提示，均选择“否(N)”。

- 双图只为蓝图设置替代文本时，两条富值仍共用三键结构，红图只有两个值。与两图均有替代文本的输入相比，除文档属性外，解包后仅少了红图的 `<v>Red square</v>`。
- 单图改用 XlsxWriter 的 `in_memory=True` 时，ZIP 条目名为 `/xl/richData/_rels/richValueRel.xml.rels`。仅去掉条目名开头的斜杠后重新打包，无提示打开，读数与重存的图片声明同单图。

### 回退值、键类型与大小写

仍以单图为母本。在首个 `v` 前分别插入 `<fb>42</fb>`、`<fb t="n">42</fb>`、`<fb t="s">42</fb>` 和 `<fb t="s">Fallback</fb>`。四次均无提示，A1 三项读数与单图相同。重存均删除 `fb`，单元格、元数据、富值声明、图片关系与 PNG 均与单图基线一致。这些结果只覆盖已识别的本地图片，无法据此判断其他功能是否使用过回退值。

| 单项改动 | 打开与重存 |
| --- | --- |
| 图片标识键省略 `t` 或改为 `t="r"` | 两次均提示修复，选择“否(N)” |
| 图片标识键改为 `_rvRel:localimageidentifier` 或 `_rvrel:localimageidentifier` | 两次均提示修复，选择“否(N)” |
| `CalcOrigin` 改为 `CALCORIGIN` | 无提示，读数同单图，重存保留大写拼法和整数值 5 |
| 只把第二个键 `CalcOrigin` 改为 `_rvrel:localimageidentifier`，保留第一个键的原拼法 | 无提示，读数同单图，重存保留两个仅大小写不同的键及值 0、5 |
| 只把结构类型 `_localImage` 改为 `_localimage` | 无提示，A1 的 `string value` 为 `########`，`formula` 为 `#UNKNOWN!`。重存保留小写类型、关系和 PNG，两个键变为 `CalcOrigin` 在前、图片标识在后，值也改为 5、0 |

**规范与 Excel 不一致，需维护者确认。** §2.6.163 称键名不区分大小写且在结构内唯一。实测中改变必需键的大小写会触发修复，保留原拼法又添加仅大小写不同的键却能重存。可选键拼法得以保留本身不能证明 Excel 按原语义使用了该键。类型名与键名是不同属性，以上结果没有覆盖其他富值类型。

## 公开文件复核

解压 EPPlus 测试集的两份公开富值文件（版本 `8049ef33`，SHA-256 前 16 位依次为 `fd9d530645374177` 和 `813ee125bdf21cfa`）。前者有 4 条富值、3 条结构，类型部件只声明全局标志。后者有 267 条富值、18 条结构和 6 个单独声明的类型。文件来源不能证明生成软件或版本。

## 未实测范围

未实测其他界面语言下无替代文本图片的 `formula` 读数、Excel 界面直接“置于单元格中”的原生写出、图片视觉呈现、接受修复后的结果、按规范逐级建立的部件关系、单类型标志的原生写出、空关系 ID、非 ASCII 键名的大小写比较、名称与计数上限、冲突目标、Strict 写出和其他平台。
