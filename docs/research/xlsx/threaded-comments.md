# 线程批注与人员目录（`xl/threadedComments/`、`xl/persons/person.xml`）

线程批注与人员目录属于 `[MS-XLSX]` 2018 扩展，线程批注根元素 `<ThreadedComments>` 首字母大写。Excel Online 写出的小写 GUID 与规范的大写限制不一致，Excel for Mac 可无修复提示读取，重存时改写为大写。Excel 打开并重存线程批注时，要求传统 `comments*.xml` 包含对应根批注的 `<author>tc={ROOT_COMMENT_GUID}</author>` 降级配对，否则会丢弃未关联线程并将 `person.xml` 裁剪为空。

## 规范

对应 `[MS-XLSX]`（Excel Extensions to the Office Open XML SpreadsheetML File Format）Threaded Comments 扩展，主命名空间均为 `http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments`，涉及类型：`CT_PersonList`、`CT_Person`、`CT_ThreadedComments`、`CT_ThreadedComment`、`CT_ThreadedCommentMentions`、`CT_Mention`。

- **人员目录 Part（`xl/persons/person.xml`）**：
  - 工作簿隐式关系类型：`http://schemas.microsoft.com/office/2017/10/relationships/person`。
  - ContentType：`application/vnd.ms-excel.person+xml`。
  - 根元素：`<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">`。
  - 子元素：`0..n` 个 `<person displayName="..." id="{GUID}" userId="..." providerId="..."/>` 与可选 `<extLst>`；`displayName` 与 `id` 必填，且 `id` 在列表内唯一。
- **线程批注 Part（`xl/threadedComments/threadedComment*.xml`）**：
  - 工作表隐式关系类型：`http://schemas.microsoft.com/office/2017/10/relationships/threadedComment`。
  - ContentType：`application/vnd.ms-excel.threadedcomments+xml`。
  - 根元素：`<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">`（首字母大写）。
  - 子元素：`0..n` 个 `<threadedComment ref="..." dT="..." personId="{GUID}" id="{GUID}" parentId="{GUID}" done="..."/>` 与可选 `<extLst>`。
  - `<threadedComment>` 内部按序包含可选 `<text>`、可选 `<mentions>`（`0..n` 个 `<mention mentionpersonId="{GUID}" mentionId="{GUID}" startIndex="..." length="..."/>`）与可选 `<extLst>`。

### GUID 的声明与词法

[MS-XLSX §5.23](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/adb84732-9fc8-48b6-bddc-6b0bcdaad940) 的 XSD 与下列正文均指定 `ST_Guid`。

| 元素与条款 | 必填 GUID | 可选 GUID |
| --- | --- | --- |
| [§2.6.203 CT_Person](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6274371e-7c5c-46e3-b661-cbeb4abfe968) | `id` | 无 |
| [§2.6.205 CT_ThreadedComment](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/42f9b03d-9662-4204-9783-dbeb324a691c) | `id`、`personId` | `parentId` |
| [§2.6.202 CT_Mention](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b03ed619-e307-4d3e-9c67-b68612274128) | `mentionpersonId`、`mentionId` | 无 |

按 [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/) Part 1 §22.9.2.4 和 [Strict 与 Transitional 两版 XSD](./revision-uids.md#规范)，`ST_Guid` 基于 `xsd:token`，折叠 XML 空白后要求花括号内用连字符分隔 8-4-4-4-12 位大写十六进制字符。上述扩展条款没有另行放宽大小写。`person/@userId` 与 `providerId` 均为 `ST_Xstring`。[MS-XLSX §2.3.7.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bdadd4b1-1532-41c1-89f1-51ac5c717fb7) 要求作者与被提及人员的引用分别对应人员目录中的标识。

## Microsoft Excel Online 16.0300（文件元数据）样本

### 原生写出

公开样本的 `docProps/app.xml` 标明 `Microsoft Excel Online` 和 `16.0300`，未提供独立构建号。文件 SHA-256 为 `4cc36c833f8857bdbd6f61d98da2a46c6a283b4505d025a7829cf54de85aeed0`。解包观察到 A2 的根批注和回复的 `id`、`personId`、回复的 `parentId` 和唯一的 `person/@id` 都使用小写十六进制字母。回复引用根批注，两条批注引用同一作者。样本不含提及。

## Excel for Mac 16.118.1（16.118.26121929）实测

### 边界输入读取与重存

以[线程批注重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/threaded-comments.xlsx)为母本。原作者 Alice 的 GUID 仅含数字，先在人员目录和两处作者引用中将该 GUID 的所有 `1` 换为大写 `E`，作为对照。由对照分别生成七份合成输入，每份只改一个属性，保留传统批注的 `tc=` 作者项与其他引用原文。

- 六份分别将 A1 根批注的 `id`、`personId`、回复的 `parentId`、Alice 的 `person/@id`、提及的 `mentionpersonId` 或 `mentionId` 改为全小写。
- 另一份仅将回复的 `parentId` 改成前三个 `A` 大写、其余小写。

对照和七份输入均无修复提示打开。逐份重存后按命名空间对比人员目录与线程批注，两份 XML 中的元素、属性值和正文均与大写对照一致。三条批注、三个人员条目、回复关系和一条提及均保留，改动的 GUID 全部转回大写。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 边界输入读取与重存

向工作簿注入 `xl/threadedComments/threadedComment1.xml` 与 `xl/persons/person.xml` 后用 Excel 打开并重存，重存结果归档于[线程批注重存样张](../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/threaded-comments.xlsx)：

- **与传统 `comments1.xml` 的 `tc={GUID}` 配对机制**（传统批注结构见[传统批注](./comments.md)）：
  - 仅注入 `threadedComment1.xml` 而不配对带 `<author>tc={ROOT_COMMENT_GUID}</author>` 的传统 `comments1.xml` 降级批注时，Excel 打开后重存会丢弃未关联的线程批注，并将 `person.xml` 裁剪为空 `<personList/>`。
  - 当 `comments1.xml` 包含对应根批注 `tc={GUID}` 作者项时，Excel 无修复提示完整识别线程、回复、`@mention` 与 `done="1"` 已解决状态，并在重存时自动重新生成含线程正文与回复的降级 `comments1.xml`。
- **`PeoplePicker` 提及人员分离**：
  - 原始合成输入中 `Bob` 以 `providerId="None"` 同时作为回复作者与 `@Bob` 提及对象；Excel 重存时自动克隆出一条新的 `<person displayName="Bob" id="{0689DE24-6CF1-FD48-8234-8DE880F73B83}" userId="bob@example.com" providerId="PeoplePicker"/>`，并将 `<mention mentionpersonId="..."/>` 重指向该 `PeoplePicker` 条目。
- **时间戳格式**：
  - Excel 保留不含时区后缀的 `xsd:dateTime`（如 `dT="2026-06-15T10:00:00.00"`）。

## 未实测范围

Windows Excel、Excel for the Web 在线新建和重存、Mac 原生新建线程批注写出、Strict 往返，以及以下 `[MS-XLSX]` 分支均未实测：

- `<threadedComment>` 省略 `ref`、`dT`、`personId` 或 `id`、`ref` 为多格区域引用、`dT` 带显式 `Z` 或 `±hh:mm` 时区偏移；
- `<personList>`、`<person>`、`<ThreadedComments>`、`<threadedComment>` 内部的 `<extLst>` 扩展节点（例如已分配任务评论扩展）；
- 同一工作簿多张工作表各自关联独立 `threadedComment*.xml` 的往返保存。
