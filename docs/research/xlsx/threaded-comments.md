# 线程批注与人员目录（`xl/threadedComments/`、`xl/persons/person.xml`）

线程批注与人员目录属于 `[MS-XLSX]` 2018 扩展，线程批注根元素 `<ThreadedComments>` 首字母大写。Excel 打开并重存线程批注时，要求传统 `comments*.xml` 包含对应根批注的 `<author>tc={ROOT_COMMENT_GUID}</author>` 降级配对，否则会丢弃未关联线程并将 `person.xml` 裁剪为空。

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

Windows Excel、Excel for the Web、Excel 原生新建线程批注写出，以及以下 `[MS-XLSX]` 分支均未实测：

- `<threadedComment>` 省略 `ref`、`dT`、`personId` 或 `id`、`ref` 为多格区域引用、`dT` 带显式 `Z` 或 `±hh:mm` 时区偏移；
- `<personList>`、`<person>`、`<ThreadedComments>`、`<threadedComment>` 内部的 `<extLst>` 扩展节点（例如已分配任务评论扩展）；
- 同一工作簿多张工作表各自关联独立 `threadedComment*.xml` 的往返保存。
